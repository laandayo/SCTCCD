using System.IO;
using System.Net;
using System.Net.Http;
using System.Text;
using ClosedXML.Excel;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.Settings;
using SCTCCD.ViewModels;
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
    public void BulkImport_EightSeparateXlsxFilesWithGenericSheetTab_CreatesEightDistinctSubjects()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), $"sctccd_8xlsx_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);

        try
        {
            var ws = new CohortWorkspace();
            var importer = new ExcelImportService();
            importer.ImportCsvText(ws, SampleDataSeeder.SampleStudentRosterTinHocK28ACsv, "Roster");

            string[] eightFiles = ["CSL", "english", "GDQP", "KTDN", "LTCB", "MMT", "PL", "TH"];
            var createdPaths = new List<string>();

            foreach (var subFile in eightFiles)
            {
                var p = Path.Combine(tempDir, $"{subFile}.xlsx");
                using var wb = new XLWorkbook();
                // Mô phỏng chính xác file .xlsx xuất từ openpyxl có tab tên "Sheet" và không có dòng BẢNG ĐIỂM MÔN
                var sheet = wb.Worksheets.Add("Sheet");
                sheet.Cell(1, 1).Value = "Mã SV";
                sheet.Cell(1, 2).Value = "Họ đệm";
                sheet.Cell(1, 3).Value = "Tên";
                sheet.Cell(1, 4).Value = "Ngày sinh";
                sheet.Cell(1, 5).Value = "HS 11";
                sheet.Cell(1, 6).Value = "HS 21";
                sheet.Cell(1, 7).Value = "TBKT";
                sheet.Cell(1, 8).Value = "Thi 1";
                sheet.Cell(1, 9).Value = "Lần 1";

                int r = 2;
                foreach (var st in ws.Classes[0].Students)
                {
                    sheet.Cell(r, 1).Value = st.StudentCode;
                    sheet.Cell(r, 2).Value = st.FirstName;
                    sheet.Cell(r, 3).Value = st.LastName;
                    sheet.Cell(r, 4).Value = st.BirthDate;
                    sheet.Cell(r, 5).Value = 8;
                    sheet.Cell(r, 6).Value = 8;
                    sheet.Cell(r, 7).Value = 8;
                    sheet.Cell(r, 8).Value = 8.5;
                    sheet.Cell(r, 9).Value = 8.3;
                    r++;
                }

                wb.SaveAs(p);
                createdPaths.Add(p);
            }

            var res = importer.ImportFiles(ws, createdPaths, "Học kỳ 1 (Năm thứ 1)", forceTargetSemester: true);

            Assert.Equal(8, res.ImportedSubjects);
            Assert.Equal(8 * 18, res.ImportedGradeRecords);
            Assert.Equal(8, ws.Classes[0].Subjects.Count);
            Assert.DoesNotContain(ws.Classes[0].Subjects, s => s.Name.Equals("Sheet", StringComparison.OrdinalIgnoreCase));
            foreach (var expectedName in eightFiles)
            {
                Assert.Contains(ws.Classes[0].Subjects, s => s.Name.Equals(expectedName, StringComparison.OrdinalIgnoreCase));
            }
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public void ExportMultiSemesterSynthesisWorkbook_FiltersDroppedStudentsPerSemesterAndBuilds3RowHeaders()
    {
        var sc = new SchoolClass
        {
            Name = "Trung cấp Tin học ứng dụng K29",
            ClassCode = "TCTHUDK29",
            AcademicYears = "2025 - 2027"
        };

        // Khởi tạo 25 học viên ở Kỳ 1
        for (int i = 1; i <= 25; i++)
        {
            sc.Students.Add(new StudentProfile
            {
                StudentCode = $"TCK29_{i:D2}",
                FirstName = "Nguyễn Văn",
                LastName = $"HV{i:D2}",
                Gender = "Nam",
                BirthDate = "01/01/2010"
            });
        }

        // Đánh dấu 3 học viên bỏ học từ Kỳ 2 (Kỳ 1 vẫn đủ 25 HV, sang Kỳ 2 & Kỳ 3 chỉ còn 22 HV!)
        sc.Students[4].DropoutDisplayChoice = "Bỏ học từ Kỳ 2";
        sc.Students[11].DropoutDisplayChoice = "Bỏ học từ Kỳ 2";
        sc.Students[19].DropoutDisplayChoice = "Bỏ học từ Kỳ 2";

        var subKy1 = new SubjectModule { Name = "Tin học đại cương", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 3 };
        var subKy2 = new SubjectModule { Name = "Cơ sở dữ liệu", Semester = "Học kỳ 2 (Năm thứ 1)", Credits = 4 };
        var subKy3 = new SubjectModule { Name = "Lập trình Web", Semester = "Học kỳ 3 (HK1 - Năm thứ 2)", Credits = 3 };

        foreach (var st in sc.Students)
        {
            subKy1.Grades.Add(new StudentSubjectGrade { StudentCode = st.StudentCode, TestAverage = 7.5, Exam1 = 8.0, Summary1 = 7.8 });
            subKy2.Grades.Add(new StudentSubjectGrade { StudentCode = st.StudentCode, TestAverage = 8.0, Exam1 = 8.5, Summary1 = 8.3 });
            subKy3.Grades.Add(new StudentSubjectGrade { StudentCode = st.StudentCode, TestAverage = 8.0, Exam1 = 9.0, Summary1 = 8.6 });
        }
        sc.Subjects.AddRange([subKy1, subKy2, subKy3]);

        var outPath = Path.Combine(Path.GetTempPath(), $"sctccd_3sem_{Guid.NewGuid():N}.xlsx");
        try
        {
            BuiltInReportEngine.ExportMultiSemesterSynthesisWorkbook(
                sc,
                ["Học kỳ 1 (Năm thứ 1)", "Học kỳ 2 (Năm thứ 1)", "Học kỳ 3 (HK1 - Năm thứ 2)"],
                new AppSettings(),
                outPath);

            Assert.True(File.Exists(outPath));
            using var wb = new XLWorkbook(outPath);
            Assert.Equal(3, wb.Worksheets.Count);
            Assert.Equal("Kỳ 1", wb.Worksheet(1).Name);
            Assert.Equal("Kỳ 2", wb.Worksheet(2).Name);
            Assert.Equal("Kỳ 3", wb.Worksheet(3).Name);

            // Kiểm tra tiêu đề 3 tầng gộp ô của môn đầu tiên (cột 7..11: KT, Thi L1/L2, Đ.MH/MĐ L1/L2)
            var ws1 = wb.Worksheet("Kỳ 1");
            Assert.Equal("Tin học đại cương", ws1.Cell(9, 7).GetString());
            Assert.Equal("KT", ws1.Cell(10, 7).GetString());
            Assert.Equal("Thi", ws1.Cell(10, 8).GetString());
            Assert.Equal("L1", ws1.Cell(11, 8).GetString());
            Assert.Equal("L2", ws1.Cell(11, 9).GetString());
            Assert.Equal("Đ.MH/MĐ", ws1.Cell(10, 10).GetString());

            // Kỳ 1 phải có đúng 25 học viên (dòng 12..36 -> dòng 37 ghi "Tổng số: 25 học sinh")
            Assert.Equal("Tổng số: 25 học sinh", ws1.Cell(12 + 25, 1).GetString());

            // Kỳ 2 và Kỳ 3 chỉ còn 22 học viên (dòng 12..33 -> dòng 34 ghi "Tổng số: 22 học sinh", không còn chứa 3 HV đã bỏ học)
            var ws2 = wb.Worksheet("Kỳ 2");
            Assert.Equal("Tổng số: 22 học sinh", ws2.Cell(12 + 22, 1).GetString());
            var exportedCodesKy2 = Enumerable.Range(12, 22).Select(r => ws2.Cell(r, 2).GetString()).ToList();
            Assert.DoesNotContain("TCK29_05", exportedCodesKy2);
            Assert.DoesNotContain("TCK29_12", exportedCodesKy2);
            Assert.DoesNotContain("TCK29_20", exportedCodesKy2);

            var ws3 = wb.Worksheet("Kỳ 3");
            Assert.Equal("Tổng số: 22 học sinh", ws3.Cell(12 + 22, 1).GetString());
        }
        finally
        {
            if (File.Exists(outPath)) File.Delete(outPath);
        }
    }

    [Fact]
    public void ExportMultiSemesterWithCourseTotalTkSheet_IncludesCreditsRowAndExcludesFlaggedStudents()
    {
        var sc = new SchoolClass
        {
            Name = "CĐ Kế toán doanh nghiệp A - Khóa 06",
            ClassCode = "CDKTDNAK06",
            AcademicYears = "2023 - 2026"
        };

        for (int i = 1; i <= 10; i++)
        {
            sc.Students.Add(new StudentProfile
            {
                StudentCode = $"CD.KTDN.A.K06.{i:D2}",
                FirstName = "Nguyễn Thị",
                LastName = $"HV{i:D2}",
                Gender = "Nữ",
                BirthDate = "01/01/2003",
                Ethnicity = "Kinh",
                PermanentAddress = "Quảng Trị"
            });
        }

        // Flag 2 học viên nghỉ học từ Kỳ 2 (không xóa khỏi phần mềm: sc.Students.Count vẫn là 10)
        sc.Students[2].DropoutDisplayChoice = "Bỏ học từ Kỳ 2";
        sc.Students[7].DropoutDisplayChoice = "Bỏ học từ Kỳ 2";

        var subTin = new SubjectModule { Name = "Tin học", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 3 };
        var subCsdl = new SubjectModule { Name = "Cơ sở dữ liệu", Semester = "Học kỳ 2 (Năm thứ 1)", Credits = 4 };
        var subQp = new SubjectModule { Name = "Quốc phòng an ninh", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 4 };

        foreach (var st in sc.Students)
        {
            subTin.Grades.Add(new StudentSubjectGrade { StudentCode = st.StudentCode, TestAverage = 8.0, Exam1 = 8.0, Summary1 = 8.0 });
            subCsdl.Grades.Add(new StudentSubjectGrade { StudentCode = st.StudentCode, TestAverage = 9.0, Exam1 = 9.0, Summary1 = 9.0 });
            subQp.Grades.Add(new StudentSubjectGrade { StudentCode = st.StudentCode, TestAverage = 7.5, Exam1 = 7.5, Summary1 = 7.5 });
        }
        sc.Subjects.AddRange([subTin, subCsdl, subQp]);

        var outPath = Path.Combine(Path.GetTempPath(), $"sctccd_tk_{Guid.NewGuid():N}.xlsx");
        try
        {
            BuiltInReportEngine.ExportMultiSemesterSynthesisWorkbook(
                sc,
                ["Học kỳ 1 (Năm thứ 1)", "Học kỳ 2 (Năm thứ 1)"],
                new AppSettings(),
                outPath,
                includeCourseTotalTkSheet: true);

            Assert.True(File.Exists(outPath));
            using var wb = new XLWorkbook(outPath);
            Assert.Equal(3, wb.Worksheets.Count);
            Assert.Equal("Kỳ 1", wb.Worksheet(1).Name);
            Assert.Equal("Kỳ 2", wb.Worksheet(2).Name);
            Assert.Equal("TK", wb.Worksheet(3).Name);

            // Kỳ 1 đủ 10 HV, Kỳ 2 còn 8 HV
            Assert.Equal("Tổng số: 10 học sinh", wb.Worksheet("Kỳ 1").Cell(12 + 10, 1).GetString());
            Assert.Equal("Tổng số: 8 học sinh", wb.Worksheet("Kỳ 2").Cell(12 + 8, 1).GetString());

            // Kiểm tra Sheet TK chuẩn mẫu
            var tk = wb.Worksheet("TK");
            Assert.Equal("BẢNG TỔNG HỢP KẾT QUẢ HỌC TẬP - RÈN LUYỆN TOÀN KHÓA", tk.Cell(4, 1).GetString());

            // Dòng 7: STT các môn (1, 2 cho môn thường tại cột 13, 14; 3 cho môn điều kiện Quốc phòng an ninh tại cột 18)
            Assert.Equal(1, (int)tk.Cell(7, 13).GetDouble());
            Assert.Equal(2, (int)tk.Cell(7, 14).GetDouble());
            Assert.Equal(3, (int)tk.Cell(7, 18).GetDouble());

            // Dòng 8: Số tín chỉ tương đương của từng môn (3, 4), Tổng tín chỉ (7) trên cột Điểm TBC TK (cột 15), và 4 cho môn ĐK (cột 18)
            Assert.Equal(3, tk.Cell(8, 13).GetDouble());
            Assert.Equal(4, tk.Cell(8, 14).GetDouble());
            Assert.Equal(7, tk.Cell(8, 15).GetDouble());
            Assert.Equal(4, tk.Cell(8, 18).GetDouble());

            // Dòng 10..17 là 8 học viên (loại bỏ 2 học viên bị Flag), dòng 18 ghi "Tổng số: 08 sinh viên."
            Assert.Equal("Tổng số: 08 sinh viên.", tk.Cell(10 + 8, 1).GetString());
            // Điểm TBC TK = (8.0*3 + 9.0*4)/7 = 60/7 = 8.6 -> Giỏi
            Assert.Equal(8.6, tk.Cell(10, 15).GetDouble());
            Assert.Equal("Giỏi", tk.Cell(10, 16).GetString());
            // Trong phần mềm vẫn giữ nguyên 10 học viên, không bị xóa!
            Assert.Equal(10, sc.Students.Count);
        }
        finally
        {
            if (File.Exists(outPath)) File.Delete(outPath);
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
        Assert.Null(baoGrade.Mark11);
        Assert.Null(baoGrade.Mark21);
        Assert.Null(baoGrade.Mark26);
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

    [Fact]
    public void SqlServerStorageService_BuildsConnectionStrings_AndNeverPersistsPasswordInSettingsJson()
    {
        var svc = new SqlServerStorageService();

        var winAuthCfg = new AppSettings
        {
            StorageMode = "SqlServer",
            SqlServerInstance = @"LOCALHOST\SQLEXPRESS",
            SqlDatabaseName = "SCTCCD_DB",
            SqlUseWindowsAuth = true,
            SqlTrustServerCertificate = true,
            SqlConnectionTimeoutSeconds = 12
        };

        var winConnStr = svc.BuildConnectionString(winAuthCfg);
        Assert.Contains("LOCALHOST\\SQLEXPRESS", winConnStr);
        Assert.Contains("SCTCCD_DB", winConnStr);
        Assert.Contains("Integrated Security=True", winConnStr);
        Assert.Contains("Trust Server Certificate=True", winConnStr);

        var sqlAuthCfg = new AppSettings
        {
            StorageMode = "SqlServer",
            SqlServerInstance = "192.168.1.50,1433",
            SqlDatabaseName = "SCTCCD_DB",
            SqlUseWindowsAuth = false,
            SqlUsername = "sctccd_admin",
            SqlTrustServerCertificate = true
        };
        svc.RuntimeSqlPassword = "SuperSecretRuntimeOnly!123";

        var sqlConnStr = svc.BuildConnectionString(sqlAuthCfg);
        Assert.Contains("sctccd_admin", sqlConnStr);
        Assert.Contains("SuperSecretRuntimeOnly!123", sqlConnStr);

        // Kiểm tra lưu settings.json không bao giờ chứa mật khẩu plaintext (chỉ lưu dạng mã hóa AES-256)
        var tempSettingsPath = Path.Combine(Path.GetTempPath(), $"sctccd_settings_{Guid.NewGuid():N}.json");
        try
        {
            sqlAuthCfg.SqlEncryptedPassword = SqlSecretProtector.Protect(svc.RuntimeSqlPassword);
            var settingsSvc = new AppSettingsService(tempSettingsPath);
            settingsSvc.Save(sqlAuthCfg);

            var writtenJson = File.ReadAllText(tempSettingsPath);
            Assert.Contains("192.168.1.50,1433", writtenJson);
            Assert.Contains("sctccd_admin", writtenJson);
            Assert.DoesNotContain("SuperSecretRuntimeOnly!123", writtenJson);
            Assert.Contains("SqlEncryptedPassword", writtenJson);
        }
        finally
        {
            if (File.Exists(tempSettingsPath)) File.Delete(tempSettingsPath);
        }
    }

    [Fact]
    public void SqlServerInitScript_ExistsAndDefinesAllRequiredTablesAndViews()
    {
        var scriptPath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "database", "SCTCCD_Init_SSMS2022.sql"));
        Assert.True(File.Exists(scriptPath), $"Không tìm thấy script SQL tại: {scriptPath}");

        var sql = File.ReadAllText(scriptPath);
        Assert.Contains("CREATE DATABASE [SCTCCD_DB]", sql);
        Assert.Contains("dbo.SchoolClasses", sql);
        Assert.Contains("dbo.Students", sql);
        Assert.Contains("dbo.Subjects", sql);
        Assert.Contains("dbo.StudentGrades", sql);
        Assert.Contains("dbo.CustomTemplates", sql);
        Assert.Contains("dbo.SubjectCatalog", sql);
        Assert.Contains("dbo.CohortAcademicYears", sql);
        Assert.Contains("dbo.AppSyncLogs", sql);
        Assert.Contains("dbo.vw_ClassOverview", sql);
        Assert.Contains("dbo.vw_StudentGradesDetail", sql);
        Assert.Contains("ROWVERSION", sql);
        Assert.Contains("COL_LENGTH(N'dbo.SchoolClasses', N'RowVersion')", sql);
        Assert.Contains("IX_AppSyncLogs_SyncedAtUtc", sql);
    }

    [Fact]
    public void CrossSchoolSearch_FiltersByKeywordClassSemesterResultAndExportsExcel()
    {
        var ws = new CohortWorkspace();
        SampleDataSeeder.SeedRealisticCohortData(ws);

        // Đánh dấu 1 học viên bị Flag bỏ học từ Kỳ 1 để kiểm tra bộ lọc DROPPED
        var flaggedStudent = ws.Classes[0].Students[0];
        flaggedStudent.DropoutDisplayChoice = "Bỏ học từ Kỳ 1";

        var allRows = SqlServerStorageService.QueryLocalWorkspaceGrades(ws, new CrossSchoolGradeSearchFilter());
        Assert.NotEmpty(allRows);

        var kwRows = SqlServerStorageService.QueryLocalWorkspaceGrades(ws, new CrossSchoolGradeSearchFilter(
            Keyword: flaggedStudent.StudentCode));
        Assert.NotEmpty(kwRows);
        Assert.All(kwRows, r => Assert.Equal(flaggedStudent.StudentCode, r.StudentCode));

        var droppedRows = SqlServerStorageService.QueryLocalWorkspaceGrades(ws, new CrossSchoolGradeSearchFilter(
            ResultFilter: "DROPPED"));
        Assert.NotEmpty(droppedRows);
        Assert.All(droppedRows, r => Assert.False(string.IsNullOrWhiteSpace(r.DropoutFromSemester)));

        var retakeRows = SqlServerStorageService.QueryLocalWorkspaceGrades(ws, new CrossSchoolGradeSearchFilter(
            ResultFilter: "RETAKE"));
        Assert.NotEmpty(retakeRows);
        Assert.All(retakeRows, r => Assert.True(r.FinalScore < 5.0));

        var tempXlsx = Path.Combine(Path.GetTempPath(), $"sctccd_cross_{Guid.NewGuid():N}.xlsx");
        try
        {
            SqlServerStorageService.ExportCrossSchoolSearchToExcel(retakeRows, tempXlsx);
            Assert.True(File.Exists(tempXlsx));

            using var wb = new XLWorkbook(tempXlsx);
            var sheet = wb.Worksheet("TraCuuToanTruong");
            Assert.Equal("BÁO CÁO TRA CỨU CHÉO ĐIỂM HỌC VIÊN TOÀN TRƯỜNG", sheet.Cell(1, 1).GetString());
            Assert.Equal(retakeRows[0].StudentCode, sheet.Cell(5, 8).GetString());
        }
        finally
        {
            if (File.Exists(tempXlsx)) File.Delete(tempXlsx);
        }
    }

    [Fact]
    public void StudentProfile_DropoutChoice_RaisesPropertyChangedWithoutGridRefreshLoop()
    {
        var st = new StudentProfile
        {
            StudentCode = "SV01",
            FirstName = "Nguyễn",
            LastName = "An"
        };

        var raised = new List<string>();
        st.PropertyChanged += (_, args) =>
        {
            if (!string.IsNullOrEmpty(args.PropertyName))
                raised.Add(args.PropertyName);
        };

        st.DropoutDisplayChoice = "Bỏ học từ Kỳ 2";

        Assert.True(st.IsFlaggedDropped);
        Assert.Equal("Bỏ học từ Kỳ 2", st.Status);
        Assert.Contains(nameof(StudentProfile.IsFlaggedDropped), raised);
        Assert.Contains(nameof(StudentProfile.Status), raised);
        Assert.Contains(nameof(StudentProfile.DropoutDisplayChoice), raised);
    }

    [Fact]
    public void ExportMultiSemester_HighlightDroppedOption_KeepsRowsAndAppliesLightYellowFill()
    {
        var sc = new SchoolClass
        {
            Name = "Trung cấp Kế toán K29",
            ClassCode = "TCKTK29",
            AcademicYears = "2025 - 2027"
        };

        for (int i = 1; i <= 5; i++)
        {
            sc.Students.Add(new StudentProfile
            {
                StudentCode = $"KT_{i:D2}",
                FirstName = "Trần Văn",
                LastName = $"HV{i:D2}",
                Gender = "Nam",
                BirthDate = "01/01/2008"
            });
        }

        // Flag HV số 3 (dòng thứ 3) nghỉ học từ Kỳ 2
        sc.Students[2].DropoutDisplayChoice = "Bỏ học từ Kỳ 2";

        var sub1 = new SubjectModule { Name = "Kế toán đại cương", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 3 };
        var sub2 = new SubjectModule { Name = "Kế toán tài chính", Semester = "Học kỳ 2 (Năm thứ 1)", Credits = 4 };
        foreach (var st in sc.Students)
        {
            sub1.Grades.Add(new StudentSubjectGrade { StudentCode = st.StudentCode, TestAverage = 8.0, Exam1 = 8.0, Summary1 = 8.0 });
            sub2.Grades.Add(new StudentSubjectGrade { StudentCode = st.StudentCode, TestAverage = 7.5, Exam1 = 7.5, Summary1 = 7.5 });
        }
        sc.Subjects.AddRange([sub1, sub2]);

        var outPath = Path.Combine(Path.GetTempPath(), $"sctccd_yellow_{Guid.NewGuid():N}.xlsx");
        try
        {
            BuiltInReportEngine.ExportMultiSemesterSynthesisWorkbook(
                sc,
                ["Học kỳ 1 (Năm thứ 1)", "Học kỳ 2 (Năm thứ 1)"],
                new AppSettings(),
                outPath,
                includeCourseTotalTkSheet: true,
                highlightFlaggedDroppedInsteadOfHiding: true);

            Assert.True(File.Exists(outPath));
            using var wb = new XLWorkbook(outPath);

            // Kỳ 1: HV số 3 vẫn đang học -> giữ đủ 5 HV và không tô vàng dòng 14
            var ws1 = wb.Worksheet("Kỳ 1");
            Assert.Equal("Tổng số: 5 học sinh", ws1.Cell(12 + 5, 1).GetString());
            Assert.NotEqual(BuiltInReportEngine.DroppedStudentHighlightFill, ws1.Cell(14, 1).Style.Fill.BackgroundColor);

            // Kỳ 2: Giữ đủ 5 HV, dòng HV số 3 (row 14) và không phải dòng khác (row 13) được tô nền vàng nhạt #FEF9C3
            var ws2 = wb.Worksheet("Kỳ 2");
            Assert.Equal("Tổng số: 5 học sinh", ws2.Cell(12 + 5, 1).GetString());
            Assert.Equal(BuiltInReportEngine.DroppedStudentHighlightFill, ws2.Cell(14, 1).Style.Fill.BackgroundColor);
            Assert.Equal(BuiltInReportEngine.DroppedStudentHighlightFill, ws2.Cell(14, 8).Style.Fill.BackgroundColor);
            Assert.NotEqual(BuiltInReportEngine.DroppedStudentHighlightFill, ws2.Cell(13, 1).Style.Fill.BackgroundColor);

            // Sheet TK: Giữ đủ 5 HV, dòng HV số 3 (row 12) được tô nền vàng nhạt
            var tk = wb.Worksheet("TK");
            Assert.Equal("Tổng số: 05 sinh viên.", tk.Cell(10 + 5, 1).GetString());
            Assert.Equal(BuiltInReportEngine.DroppedStudentHighlightFill, tk.Cell(12, 1).Style.Fill.BackgroundColor);
            Assert.NotEqual(BuiltInReportEngine.DroppedStudentHighlightFill, tk.Cell(11, 1).Style.Fill.BackgroundColor);
        }
        finally
        {
            if (File.Exists(outPath)) File.Delete(outPath);
        }
    }

    [Fact]
    public void ExcludeFromSummary_AndZeroScoreFill_ExcludesFromTotalsWhileDisplayingAndShadesZeroCells()
    {
        var sc = new SchoolClass
        {
            Name = "Trung cấp Công nghệ thông tin K30",
            ClassCode = "TCCNTTK30",
            AcademicYears = "2025 - 2027"
        };

        sc.Students.Add(new StudentProfile
        {
            StudentCode = "SV01",
            FirstName = "Lê",
            LastName = "Minh",
            Gender = "Nam",
            BirthDate = "10/10/2008"
        });
        sc.Students.Add(new StudentProfile
        {
            StudentCode = "SV02",
            FirstName = "Phạm",
            LastName = "Hoa",
            Gender = "Nữ",
            BirthDate = "12/05/2008"
        });

        // Môn 1: 4 TC (Tính vào điểm tổng kết), Môn 2: 2 TC (KHÔNG tính vào điểm tổng kết)
        var subCounted = new SubjectModule
        {
            Name = "Lập trình C#",
            SubjectCode = "LTC",
            Semester = "Học kỳ 1 (Năm thứ 1)",
            Credits = 4,
            ExcludeFromSummary = false
        };
        var subExcluded = new SubjectModule
        {
            Name = "Sinh hoạt đầu khóa",
            SubjectCode = "SHDK",
            Semester = "Học kỳ 1 (Năm thứ 1)",
            Credits = 2,
            ExcludeFromSummary = true
        };

        // SV01: Môn tính = 8.0, Môn không tính = 0.0 -> Điểm TBC kỳ và TBC TK phải giữ 8.0, Tổng TC = 4, ô 0.0 tô xám nhạt!
        subCounted.Grades.Add(new StudentSubjectGrade { StudentCode = "SV01", TestAverage = 8.0, Exam1 = 8.0, Summary1 = 8.0 });
        subExcluded.Grades.Add(new StudentSubjectGrade { StudentCode = "SV01", TestAverage = 0.0, Exam1 = 0.0, Summary1 = 0.0 });

        // SV02: Môn tính = 0.0, Môn không tính = 10.0 -> Điểm TBC = 0.0 (được tô xám nhạt!), không bị môn 10.0 kéo lên!
        subCounted.Grades.Add(new StudentSubjectGrade { StudentCode = "SV02", TestAverage = 0.0, Exam1 = 0.0, Summary1 = 0.0 });
        subExcluded.Grades.Add(new StudentSubjectGrade { StudentCode = "SV02", TestAverage = 10.0, Exam1 = 10.0, Summary1 = 10.0 });

        sc.Subjects.AddRange([subCounted, subExcluded]);

        var multiPath = Path.Combine(Path.GetTempPath(), $"sctccd_ex0_{Guid.NewGuid():N}.xlsx");
        var subPath = Path.Combine(Path.GetTempPath(), $"sctccd_sub0_{Guid.NewGuid():N}.xlsx");
        try
        {
            BuiltInReportEngine.ExportMultiSemesterSynthesisWorkbook(
                sc,
                ["Học kỳ 1 (Năm thứ 1)"],
                new AppSettings(),
                multiPath,
                includeCourseTotalTkSheet: true);

            using var wb = new XLWorkbook(multiPath);
            var ws1 = wb.Worksheet("Kỳ 1");

            // Vẫn hiển thị cả 2 môn (cột 7..11 và cột 12..16), summaryStartCol = 17
            Assert.Equal("Lập trình C#", ws1.Cell(9, 7).GetString());
            Assert.Equal("Sinh hoạt đầu khóa", ws1.Cell(9, 12).GetString());
            // Tổng tín chỉ ở dòng 8 cột TBC (cột 17) chỉ tính 4 TC của môn có tính tổng kết!
            Assert.Equal(4, ws1.Cell(8, 17).GetDouble());
            // Điểm TBC kỳ của SV01 (row 12) = 8.0, của SV02 (row 13) = 0.0
            Assert.Equal(8.0, ws1.Cell(12, 17).GetDouble());
            Assert.Equal(0.0, ws1.Cell(13, 17).GetDouble());
            // Ô điểm = 0 của SV01 ở môn 2 (KT cột 12, Đ.MH L1 cột 15) được tô nền xám nhạt #646464
            Assert.Equal(BuiltInReportEngine.ZeroScoreHighlightFill, ws1.Cell(12, 12).Style.Fill.BackgroundColor);
            Assert.Equal(BuiltInReportEngine.ZeroScoreHighlightFill, ws1.Cell(12, 15).Style.Fill.BackgroundColor);
            Assert.NotEqual(BuiltInReportEngine.ZeroScoreHighlightFill, ws1.Cell(12, 7).Style.Fill.BackgroundColor);
            // Ô điểm TBC = 0 của SV02 (row 13, col 17) cũng được tô xám nhạt
            Assert.Equal(BuiltInReportEngine.ZeroScoreHighlightFill, ws1.Cell(13, 17).Style.Fill.BackgroundColor);

            // Kiểm tra Sheet TK: cả 2 môn đều hiển thị, tổng TC ở cột TBC TK (col 15) = 4, TBC TK SV01 = 8.0, SV02 = 0.0
            var tk = wb.Worksheet("TK");
            Assert.Equal(4, tk.Cell(8, 15).GetDouble());
            Assert.Equal(8.0, tk.Cell(10, 15).GetDouble());
            Assert.Equal(0.0, tk.Cell(11, 15).GetDouble());
            Assert.Equal(BuiltInReportEngine.ZeroScoreHighlightFill, tk.Cell(10, 14).Style.Fill.BackgroundColor);
            Assert.Equal(BuiltInReportEngine.ZeroScoreHighlightFill, tk.Cell(11, 13).Style.Fill.BackgroundColor);

            // Kiểm tra xuất Bảng điểm môn 30 cột: ô = 0 (TBKT col 15, Thi1 col 16, TKM1 col 19) được tô xám nhạt
            ExcelImportService.ExportMultipleSubjectsToSingleExcel(
                sc,
                [subExcluded],
                subPath,
                new AppSettings(),
                MultiSubjectSheetLayout.Standard30ColGradeList);
            using var subWb = new XLWorkbook(subPath);
            var sSheet = subWb.Worksheet(1);
            Assert.Equal(BuiltInReportEngine.ZeroScoreHighlightFill, sSheet.Cell(6, 15).Style.Fill.BackgroundColor);
            Assert.Equal(BuiltInReportEngine.ZeroScoreHighlightFill, sSheet.Cell(6, 16).Style.Fill.BackgroundColor);
            Assert.Equal(BuiltInReportEngine.ZeroScoreHighlightFill, sSheet.Cell(6, 19).Style.Fill.BackgroundColor);
            Assert.NotEqual(BuiltInReportEngine.ZeroScoreHighlightFill, sSheet.Cell(7, 19).Style.Fill.BackgroundColor);
        }
        finally
        {
            if (File.Exists(multiPath)) File.Delete(multiPath);
            if (File.Exists(subPath)) File.Delete(subPath);
        }
    }

    [Fact]
    public void SubjectCatalog_ImportsExcelMatchesPrefixedFilenamesAndPopulatesCreditsOnBulkImport()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), $"sctccd_cat_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);

        try
        {
            // 1. Tạo file Excel danh mục giống hệt ảnh người dùng (Mã môn, Tên môn, ĐVHT)
            var catalogPath = Path.Combine(tempDir, "DanhMucMonHoc.xlsx");
            using (var catWb = new XLWorkbook())
            {
                var sheet = catWb.Worksheets.Add("MonHoc");
                sheet.Cell(1, 2).Value = "Mã môn";
                sheet.Cell(1, 3).Value = "Tên môn";
                sheet.Cell(1, 8).Value = "ĐVHT";

                sheet.Cell(2, 2).Value = "DL-GDTC";
                sheet.Cell(2, 3).Value = "Giáo dục thể chất";
                sheet.Cell(2, 8).Value = 2;

                sheet.Cell(3, 2).Value = "DL-KNGTDL";
                sheet.Cell(3, 3).Value = "Kỹ năng giao tiếp trong du lịch";
                sheet.Cell(3, 8).Value = 3;

                sheet.Cell(4, 2).Value = "CBMA-CB";
                sheet.Cell(4, 3).Value = "Kỹ thuật cơ bản về chế biến món ăn";
                sheet.Cell(4, 8).Value = 5;

                catWb.SaveAs(catalogPath);
            }

            var ws = new CohortWorkspace();
            var importer = new ExcelImportService();
            importer.ImportCsvText(ws, SampleDataSeeder.SampleStudentRosterTinHocK28ACsv, "Roster");

            var (added, updated) = SubjectCatalogService.ImportCatalogFromExcel(ws, catalogPath);
            Assert.Equal(3, added);
            Assert.Equal(0, updated);
            Assert.Equal(3, ws.SubjectCatalog.Count);

            // 2. Kiểm tra đối chiếu tên file có tiền tố "K1 ..." hoặc bị cắt ngắn
            var hit1 = SubjectCatalogService.MatchFromCatalog(ws.SubjectCatalog, "K1 GIÁO DỤC THỂ CHẤT");
            Assert.NotNull(hit1);
            Assert.Equal("DL-GDTC", hit1!.SubjectCode);
            Assert.Equal(2, hit1.Credits);

            var hit2 = SubjectCatalogService.MatchFromCatalog(ws.SubjectCatalog, "K1 KỸ NĂNG GIAO TIẾP TRONG DU");
            Assert.NotNull(hit2);
            Assert.Equal("Kỹ năng giao tiếp trong du lịch", hit2!.Name);
            Assert.Equal(3, hit2.Credits);

            // 3. Tạo 2 file bảng điểm giống tên file thực tế của người dùng và import tự động (không truyền override)
            var gradeFile1 = Path.Combine(tempDir, "K1 GIÁO DỤC THỂ CHẤT.xlsx");
            var gradeFile2 = Path.Combine(tempDir, "k1 kỹ thuật cơ bản về chế biến món.xlsx");

            void WriteDummyGradeFile(string filePath)
            {
                using var wb = new XLWorkbook();
                var s = wb.Worksheets.Add("Sheet");
                s.Cell(1, 1).Value = "Mã SV";
                s.Cell(1, 2).Value = "Họ đệm";
                s.Cell(1, 3).Value = "Tên";
                s.Cell(1, 4).Value = "HS 11";
                s.Cell(1, 5).Value = "TBKT";
                s.Cell(1, 6).Value = "Thi 1";
                s.Cell(1, 7).Value = "Lần 1";

                int r = 2;
                foreach (var st in ws.Classes[0].Students)
                {
                    s.Cell(r, 1).Value = st.StudentCode;
                    s.Cell(r, 2).Value = st.FirstName;
                    s.Cell(r, 3).Value = st.LastName;
                    s.Cell(r, 5).Value = 8.0;
                    s.Cell(r, 6).Value = 8.5;
                    s.Cell(r, 7).Value = 8.3;
                    r++;
                }
                wb.SaveAs(filePath);
            }

            WriteDummyGradeFile(gradeFile1);
            WriteDummyGradeFile(gradeFile2);

            var summary = importer.ImportFiles(ws, [gradeFile1, gradeFile2], "Học kỳ 3 (HK1 - Năm thứ 2)", forceTargetSemester: true);
            Assert.Equal(2, summary.ImportedSubjects);

            var subGdtc = ws.Classes[0].Subjects.First(s => s.SubjectCode == "DL-GDTC");
            Assert.Equal("Giáo dục thể chất", subGdtc.Name);
            Assert.Equal(2, subGdtc.Credits);

            var subCbma = ws.Classes[0].Subjects.First(s => s.SubjectCode == "CBMA-CB");
            Assert.Equal("Kỹ thuật cơ bản về chế biến món ăn", subCbma.Name);
            Assert.Equal(5, subCbma.Credits);
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public void CohortCatalog_ExtractsKhoaFromClassNameAndBulkUpdatesAcademicYears()
    {
        // 1. Nhận diện Khóa từ nhiều cách viết tiếng Việt (khóa 28, khoá 28, K28...)
        Assert.Equal("Khóa 28", CohortCatalogHelper.ExtractCohortLabel("Trung cấp Điện công nghiệp và dân dụng D khóa 28"));
        Assert.Equal("Khóa 28", CohortCatalogHelper.ExtractCohortLabel("Trung cấp Điện công nghiệp và dân dụng D khoá 28"));
        Assert.Equal("Khóa 29", CohortCatalogHelper.ExtractCohortLabel("Chế biến món ăn B K29"));
        Assert.Equal("Khóa 28", CohortCatalogHelper.ExtractCohortLabel("TCTHUDAK28"));

        Assert.Equal("2024 - 2026", CohortCatalogHelper.ResolveAcademicYearsForCohort("Khóa 28"));
        Assert.Equal("2025 - 2027", CohortCatalogHelper.ResolveAcademicYearsForCohort("Khóa 29"));

        // 2. Sửa hàng loạt các lớp hiện có đang bị gán sai niên khóa
        var classes = new List<SchoolClass>
        {
            new() { Name = "Trung cấp Điện công nghiệp và dân dụng D khoá 28", AcademicYears = "2025 - 2027" },
            new() { Name = "Trung cấp Tin học ứng dụng A khóa 28", AcademicYears = "2025 - 2027" },
            new() { Name = "Trung cấp Chế biến món ăn B khóa 29", AcademicYears = "2020 - 2022" }
        };

        var customMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["Khóa 28"] = "2024 - 2026",
            ["Khóa 29"] = "2025 - 2027"
        };

        int updated = CohortCatalogHelper.BulkApplyCohortAndYears(classes, customMap, detectFromNameFirst: true);
        Assert.Equal(3, updated);
        Assert.Equal("Khóa 28", classes[0].CohortLabel);
        Assert.Equal("2024 - 2026", classes[0].AcademicYears);
        Assert.Equal("Khóa 28", classes[1].CohortLabel);
        Assert.Equal("2024 - 2026", classes[1].AcademicYears);
        Assert.Equal("Khóa 29", classes[2].CohortLabel);
        Assert.Equal("2025 - 2027", classes[2].AcademicYears);

        // 3. Khi import Danh sách học viên, tự động nhận diện Khóa 28 -> 2024 - 2026
        var ws = new CohortWorkspace();
        var importer = new ExcelImportService();
        importer.ImportCsvText(ws, SampleDataSeeder.SampleStudentRosterTinHocK28ACsv, "RosterK28");
        Assert.Single(ws.Classes);
        Assert.Equal("Khóa 28", ws.Classes[0].CohortLabel);
        Assert.Equal("2024 - 2026", ws.Classes[0].AcademicYears);

        // 4. Lớp tạo mới không còn gán cứng MajorName = "Kỹ thuật chế biến món ăn"
        var blankClass = new SchoolClass();
        Assert.Equal(string.Empty, blankClass.MajorName);
    }

    [Fact]
    public void ExcelExport_AppliesLighterGrayForBelowFiveAndHidesDropoutNoteBeforeDropoutSemester()
    {
        // 1. Kiểm tra trực tiếp ApplyScoreCellFill với các ngưỡng 0, >0 & <5, >=5
        using (var unitWb = new XLWorkbook())
        {
            var ws = unitWb.Worksheets.Add("FillCheck");
            var c0 = ws.Cell(1, 1);
            var cHalf = ws.Cell(1, 2);
            var cBelow5 = ws.Cell(1, 3);
            var cExact5 = ws.Cell(1, 4);
            var cHigh = ws.Cell(1, 5);
            var defaultBg = cExact5.Style.Fill.BackgroundColor;

            BuiltInReportEngine.ApplyScoreCellFill(c0, 0.0);
            BuiltInReportEngine.ApplyScoreCellFill(cHalf, 0.5);
            BuiltInReportEngine.ApplyScoreCellFill(cBelow5, 4.9);
            BuiltInReportEngine.ApplyScoreCellFill(cExact5, 5.0);
            BuiltInReportEngine.ApplyScoreCellFill(cHigh, 8.5);

            Assert.Equal(BuiltInReportEngine.ZeroScoreHighlightFill, c0.Style.Fill.BackgroundColor);
            Assert.Equal(BuiltInReportEngine.BelowFiveScoreHighlightFill, cHalf.Style.Fill.BackgroundColor);
            Assert.Equal(BuiltInReportEngine.BelowFiveScoreHighlightFill, cBelow5.Style.Fill.BackgroundColor);
            Assert.Equal(defaultBg, cExact5.Style.Fill.BackgroundColor);
            Assert.Equal(defaultBg, cHigh.Style.Fill.BackgroundColor);
        }

        // 2. Kiểm tra trên workbook xuất 3 kỳ + TK với học viên A bỏ học từ Kỳ 2 và điểm = 0 / 3.5 / 5.0 / 8.0
        var sc = new SchoolClass
        {
            Name = "Trung cấp Tin học ứng dụng A khóa 28",
            ClassCode = "TCTHUDAK28",
            AcademicYears = "2024 - 2026"
        };

        var stActive = new StudentProfile
        {
            StudentCode = "SV01",
            FirstName = "Trần",
            LastName = "Bình",
            Gender = "Nam",
            BirthDate = "01/01/2008"
        };
        var stDropKy2 = new StudentProfile
        {
            StudentCode = "SV02",
            FirstName = "Nguyễn",
            LastName = "A",
            Gender = "Nam",
            BirthDate = "02/02/2008"
        };
        stDropKy2.DropoutDisplayChoice = "Bỏ học từ Kỳ 2";
        sc.Students.AddRange([stActive, stDropKy2]);

        var sub1 = new SubjectModule { Name = "Tin học đại cương", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 3 };
        var sub2 = new SubjectModule { Name = "Cơ sở dữ liệu", Semester = "Học kỳ 2 (Năm thứ 1)", Credits = 4 };
        var sub3 = new SubjectModule { Name = "Lập trình Web", Semester = "Học kỳ 3 (HK1 - Năm thứ 2)", Credits = 3 };

        // SV01: KT=0.0 (xám đậm #616161), Thi=3.5 (xám nhạt #BDBDBD), TKM=5.0 (không tô)
        sub1.Grades.Add(new StudentSubjectGrade { StudentCode = "SV01", TestAverage = 0.0, Exam1 = 3.5, Summary1 = 5.0 });
        sub2.Grades.Add(new StudentSubjectGrade { StudentCode = "SV01", TestAverage = 8.0, Exam1 = 8.0, Summary1 = 8.0 });
        sub3.Grades.Add(new StudentSubjectGrade { StudentCode = "SV01", TestAverage = 7.0, Exam1 = 7.0, Summary1 = 7.0 });

        // SV02 (bỏ học từ Kỳ 2): Kỳ 1 có điểm bình thường; Ghi chú trên sheet Kỳ 1 PHẢI trống!
        sub1.Grades.Add(new StudentSubjectGrade { StudentCode = "SV02", TestAverage = 4.0, Exam1 = 6.0, Summary1 = 5.2 });
        sc.Subjects.AddRange([sub1, sub2, sub3]);

        // Kiểm tra trực tiếp GradeCalculator theo từng kỳ
        var synKy1 = GradeCalculator.BuildSemesterSynthesis(sc, "Học kỳ 1 (Năm thứ 1)");
        Assert.Equal(string.Empty, synKy1.Rows.First(r => r.Student.StudentCode == "SV02").Note);

        var synKy2 = GradeCalculator.BuildSemesterSynthesis(sc, "Học kỳ 2 (Năm thứ 1)", includeFlaggedDropped: true);
        Assert.Equal("Bỏ học từ Kỳ 2", synKy2.Rows.First(r => r.Student.StudentCode == "SV02").Note);

        var synKy3 = GradeCalculator.BuildSemesterSynthesis(sc, "Học kỳ 3 (HK1 - Năm thứ 2)", includeFlaggedDropped: true);
        Assert.Equal("Bỏ học từ Kỳ 2", synKy3.Rows.First(r => r.Student.StudentCode == "SV02").Note);

        var outPath = Path.Combine(Path.GetTempPath(), $"sctccd_b5_note_{Guid.NewGuid():N}.xlsx");
        var subPath = Path.Combine(Path.GetTempPath(), $"sctccd_b5_sub_{Guid.NewGuid():N}.xlsx");
        try
        {
            BuiltInReportEngine.ExportMultiSemesterSynthesisWorkbook(
                sc,
                ["Học kỳ 1 (Năm thứ 1)", "Học kỳ 2 (Năm thứ 1)", "Học kỳ 3 (HK1 - Năm thứ 2)"],
                new AppSettings(),
                outPath,
                includeCourseTotalTkSheet: true,
                highlightFlaggedDroppedInsteadOfHiding: true);

            using var wb = new XLWorkbook(outPath);

            // Sheet Kỳ 1: 1 môn => col 7 KT, col 8 Thi L1, col 10 Đ.MH L1, col 15 Ghi chú (summaryStartCol = 12)
            var ws1 = wb.Worksheet("Kỳ 1");
            Assert.Equal(BuiltInReportEngine.ZeroScoreHighlightFill, ws1.Cell(12, 7).Style.Fill.BackgroundColor);
            Assert.Equal(BuiltInReportEngine.BelowFiveScoreHighlightFill, ws1.Cell(12, 8).Style.Fill.BackgroundColor);
            Assert.NotEqual(BuiltInReportEngine.BelowFiveScoreHighlightFill, ws1.Cell(12, 10).Style.Fill.BackgroundColor);
            Assert.Equal(BuiltInReportEngine.BelowFiveScoreHighlightFill, ws1.Cell(13, 7).Style.Fill.BackgroundColor); // SV02 KT=4.0
            Assert.Equal(string.Empty, ws1.Cell(13, 15).GetString()); // SV02 bỏ học từ Kỳ 2 -> Ghi chú Kỳ 1 trống!

            // Sheet Kỳ 2 và Kỳ 3 (highlightFlaggedDroppedInsteadOfHiding = true): Ghi chú hiển thị "Bỏ học từ Kỳ 2"
            var ws2 = wb.Worksheet("Kỳ 2");
            Assert.Equal("Bỏ học từ Kỳ 2", ws2.Cell(13, 15).GetString());

            var ws3 = wb.Worksheet("Kỳ 3");
            Assert.Equal("Bỏ học từ Kỳ 2", ws3.Cell(13, 15).GetString());

            // Sheet TK: Ghi chú của SV02 cũng hiển thị "Bỏ học từ Kỳ 2"
            var tk = wb.Worksheet("TK");
            int tkNoteCol = 12 + 3 + 3 + 1; // 12 info + 3 regular subs + TBC, XLHT, XLHK + note = 19
            Assert.Equal("Bỏ học từ Kỳ 2", tk.Cell(11, tkNoteCol).GetString());

            // Xuất bảng điểm 30 cột: ô 0.0 -> #616161, ô 3.5 -> #BDBDBD, ô 5.0 -> không tô
            ExcelImportService.ExportMultipleSubjectsToSingleExcel(
                sc,
                [sub1],
                subPath,
                new AppSettings(),
                MultiSubjectSheetLayout.Standard30ColGradeList);
            using var subWb = new XLWorkbook(subPath);
            var sSheet = subWb.Worksheet(1);
            Assert.Equal(BuiltInReportEngine.ZeroScoreHighlightFill, sSheet.Cell(6, 15).Style.Fill.BackgroundColor);
            Assert.Equal(BuiltInReportEngine.BelowFiveScoreHighlightFill, sSheet.Cell(6, 16).Style.Fill.BackgroundColor);
            Assert.NotEqual(BuiltInReportEngine.BelowFiveScoreHighlightFill, sSheet.Cell(6, 19).Style.Fill.BackgroundColor);
        }
        finally
        {
            if (File.Exists(outPath)) File.Delete(outPath);
            if (File.Exists(subPath)) File.Delete(subPath);
        }
    }

    [Fact]
    public void CohortFilter_ReturnsDistinctOrderedCohortsAndFiltersClasses()
    {
        var classes = new List<SchoolClass>
        {
            new() { Name = "Trung cấp Công nghệ ô tô C khóa 29" },
            new() { Name = "Trung cấp Điện công nghiệp D khóa 28", CohortLabel = "Khóa 28" },
            new() { Name = "Trung cấp Tin học ứng dụng A khoá 28" },
            new() { Name = "Lớp chưa gắn khóa" }
        };

        var labels = CohortCatalogHelper.GetDistinctCohortLabels(classes);
        Assert.Equal(["Khóa 28", "Khóa 29", "Chưa phân khóa"], labels);

        var k28 = CohortCatalogHelper.FilterClassesByCohort(classes, "Khóa 28");
        Assert.Equal(2, k28.Count);
        var k29 = CohortCatalogHelper.FilterClassesByCohort(classes, "Khóa 29");
        Assert.Single(k29);
        var unassigned = CohortCatalogHelper.FilterClassesByCohort(classes, "Chưa phân khóa");
        Assert.Single(unassigned);
        var all = CohortCatalogHelper.FilterClassesByCohort(classes, "ALL");
        Assert.Equal(4, all.Count);
    }

    [Fact]
    public void RetakeList_AutoIncludesLowTbktRespectsUncheckAndExportsFile1Layout()
    {
        var sc = new SchoolClass
        {
            Name = "TC Kế toán doanh nghiệp A - K29",
            ClassCode = "TCKTDNAK29",
            AcademicYears = "2024 - 2026"
        };
        var s1 = new StudentProfile { StudentCode = "TC03K29A02", FirstName = "Hồ Văn", LastName = "Dương", BirthDate = "12/07/2004" };
        var s2 = new StudentProfile { StudentCode = "TC03K29A08", FirstName = "Hồ Quang", LastName = "Huy", BirthDate = "26/09/2009" };
        var s3 = new StudentProfile { StudentCode = "TC03K29A09", FirstName = "Hồ Thị", LastName = "Mai", BirthDate = "05/04/2005" };
        var s4 = new StudentProfile { StudentCode = "TC03K29A10", FirstName = "Hồ Thị Minh", LastName = "Huyền", BirthDate = "19/07/2006" };
        sc.Students.AddRange([s1, s2, s3, s4]);

        var sub = new SubjectModule
        {
            Name = "Cơ sở dữ liệu",
            Semester = "Học kỳ 1 (Năm thứ 1)",
            Credits = 3,
            ExamDate = "20/12/2026",
            ExamRoom = "P.201"
        };
        // s1: TBKT = 4.2 (<5) -> auto vào thi lại + flag vàng
        sub.Grades.Add(new StudentSubjectGrade { StudentCode = s1.StudentCode, TestAverage = 4.2 });
        // s2: TBKT = 6.0, Thi L1 = 4.0, TKM = 4.8 -> vào thi lại
        sub.Grades.Add(new StudentSubjectGrade { StudentCode = s2.StudentCode, TestAverage = 6.0, Exam1 = 4.0, Summary1 = 4.8 });
        // s3: TBKT = 4.5 (<5) nhưng bị người dùng bỏ tích
        sub.Grades.Add(new StudentSubjectGrade { StudentCode = s3.StudentCode, TestAverage = 4.5 });
        // s4: Đạt bình thường
        sub.Grades.Add(new StudentSubjectGrade { StudentCode = s4.StudentCode, TestAverage = 7.5, Exam1 = 8.0, Summary1 = 7.8 });
        sc.Subjects.Add(sub);

        Assert.True(GradeCalculator.IsLowTestAverage(sub.Grades[0]));
        Assert.True(GradeCalculator.NeedsRetake(sub.Grades[0], s1));
        Assert.False(GradeCalculator.IsLowTestAverage(sub.Grades[1]));
        Assert.True(GradeCalculator.NeedsRetake(sub.Grades[1], s2));
        Assert.False(GradeCalculator.NeedsRetake(sub.Grades[3], s4));

        var excluded = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            GradeCalculator.BuildRetakeCandidateKey(sub.Id, s3.StudentCode)
        };
        var candidates = GradeCalculator.BuildRetakeCandidatesForSubject(sc, sub, excluded);
        Assert.Equal(3, candidates.Count);
        Assert.Equal(2, candidates.Count(c => c.IsIncluded));
        Assert.False(candidates.First(c => c.Student.StudentCode == s3.StudentCode).IsIncluded);

        var retakePath = Path.Combine(Path.GetTempPath(), $"sctccd_retake_{Guid.NewGuid():N}.xlsx");
        var multiPath = Path.Combine(Path.GetTempPath(), $"sctccd_multi_retake_{Guid.NewGuid():N}.xlsx");
        try
        {
            var includedStudents = candidates.Where(c => c.IsIncluded).Select(c => c.Student).ToList();
            BuiltInReportEngine.ExportRetakeExamListWorkbook(sc, [(sub, includedStudents)], new AppSettings(), retakePath);

            using (var wb = new XLWorkbook(retakePath))
            {
                var ws = wb.Worksheet(1);
                Assert.Equal("DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN (LẦN 2)", ws.Cell(3, 1).GetString());
                Assert.Equal("TT", ws.Cell(8, 1).GetString());
                Assert.Equal("SBD", ws.Cell(8, 2).GetString());
                Assert.Equal("Họ và tên", ws.Cell(8, 4).GetString());
                Assert.Equal("Ghi chú", ws.Cell(8, 10).GetString());
                Assert.Equal(1, (int)ws.Cell(10, 2).GetDouble());
                Assert.Equal("Hồ Văn", ws.Cell(10, 4).GetString());
                Assert.Equal("Dương", ws.Cell(10, 5).GetString());
                Assert.Equal(2, (int)ws.Cell(11, 2).GetDouble());
                Assert.Equal("   Danh sách gồm 2 học sinh", ws.Cell(14, 1).GetString());
                Assert.Equal("PHÒNG ĐÀO TẠO", ws.Cell(17, 1).GetString());
                Assert.Equal("CÁN BỘ COI THI", ws.Cell(17, 6).GetString());
            }

            // Kiểm tra tích hợp vào file Tổng hợp kỳ
            BuiltInReportEngine.ExportMultiSemesterSynthesisWorkbook(
                sc,
                ["Học kỳ 1 (Năm thứ 1)"],
                new AppSettings(),
                multiPath,
                includeCourseTotalTkSheet: false,
                highlightFlaggedDroppedInsteadOfHiding: true,
                includeRetakeExamSheets: true,
                excludedRetakeKeys: excluded);

            using (var mwb = new XLWorkbook(multiPath))
            {
                Assert.Equal(2, mwb.Worksheets.Count);
                Assert.Equal("Kỳ 1", mwb.Worksheet(1).Name);
                Assert.StartsWith("ThiLai_", mwb.Worksheet(2).Name);
                Assert.Equal("   Danh sách gồm 2 học sinh", mwb.Worksheet(2).Cell(14, 1).GetString());
            }
        }
        finally
        {
            if (File.Exists(retakePath)) File.Delete(retakePath);
            if (File.Exists(multiPath)) File.Delete(multiPath);
        }
    }

    [Fact]
    public void InspectMode_DefaultsTrueOnStartupAndBlocksMutations()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), $"sctccd_inspect_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);
        try
        {
            var wsPath = Path.Combine(tempDir, "ws.json");
            var settingsService = new AppSettingsService(Path.Combine(tempDir, "settings.json"));
            var storageService = new WorkspaceStorageService(wsPath);
            var shell = new AppShellController(settingsService, storageService);

            Assert.True(shell.IsInspectMode);
            Assert.False(shell.IsEditMode);
            Assert.False(shell.GuardEditMode("test"));

            var originalText = File.Exists(wsPath) ? File.ReadAllText(wsPath) : string.Empty;
            shell.Workspace.Classes[0].Name = "THAY ĐỔI BỊ CHẶN";
            shell.SaveWorkspace();
            Assert.Contains("Chế độ Dò", shell.StatusText);
            Assert.Equal(originalText, File.Exists(wsPath) ? File.ReadAllText(wsPath) : string.Empty);

            shell.IsInspectMode = false;
            Assert.True(shell.IsEditMode);
            Assert.True(shell.GuardEditMode("test"));
            shell.SaveWorkspace();
            Assert.Contains("Đã lưu dữ liệu", shell.StatusText);
            var reloaded = storageService.Load(wsPath);
            Assert.Equal("THAY ĐỔI BỊ CHẶN", reloaded.Classes[0].Name);
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public void StudentDetailSummaryService_CalculatesStatsAndExportsTranscript()
    {
        var sc = new SchoolClass { Name = "TC Tin học A khóa 28", ClassCode = "TCTHUDAK28", AcademicYears = "2024 - 2026" };
        var st = new StudentProfile { StudentCode = "TC04K28A01", FirstName = "Hoàng Vũ Ngọc", LastName = "Ánh", Gender = "Nam", BirthDate = "01/08/2009" };
        sc.Students.Add(st);

        var sub1 = new SubjectModule { Name = "Tin học", SubjectCode = "TH", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 3 };
        var sub2 = new SubjectModule { Name = "Cơ sở dữ liệu", SubjectCode = "CSDL", Semester = "Học kỳ 2 (Năm thứ 1)", Credits = 4 };
        var sub3 = new SubjectModule { Name = "Sinh hoạt lớp", SubjectCode = "SHL", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 2, ExcludeFromSummary = true };

        sub1.Grades.Add(new StudentSubjectGrade { StudentCode = st.StudentCode, TestAverage = 8.0, Exam1 = 8.0, Summary1 = 8.0 });
        sub2.Grades.Add(new StudentSubjectGrade { StudentCode = st.StudentCode, TestAverage = 4.0, Exam1 = 4.5, Summary1 = 4.3 });
        sub3.Grades.Add(new StudentSubjectGrade { StudentCode = st.StudentCode, TestAverage = 9.0, Exam1 = 9.0, Summary1 = 9.0 });
        sc.Subjects.AddRange([sub1, sub2, sub3]);

        var summary = StudentDetailSummaryService.BuildSummary(sc, st);
        Assert.Equal(3, summary.TotalSubjectsCount);
        Assert.Equal(1, summary.PassedSubjectsCount);
        Assert.Equal(1, summary.RetakeSubjectsCount);
        Assert.Equal(1, summary.LowTbktCount);
        Assert.Equal(7.0, summary.TotalCountedCredits);
        Assert.Equal(3.0, summary.PassedCountedCredits);
        // GPA = (8.0*3 + 4.3*4) / 7 = 41.2 / 7 = 5.89
        Assert.Equal(5.89, summary.OverallGpa);

        var outPath = Path.Combine(Path.GetTempPath(), $"sctccd_transcript_{Guid.NewGuid():N}.xlsx");
        try
        {
            StudentDetailSummaryService.ExportStudentTranscriptExcel(summary, new AppSettings(), outPath);
            Assert.True(File.Exists(outPath));
            using var wb = new XLWorkbook(outPath);
            var ws = wb.Worksheet(1);
            Assert.Equal("PHIẾU TỔNG HỢP ĐIỂM & HỒ SƠ HỌC VIÊN", ws.Cell(4, 1).GetString());
            // Dòng 11 (sub2 CSDL có TBKT = 4.0) được tô vàng #FEF08A
            Assert.Equal(XLColor.FromHtml("#FEF08A"), ws.Cell(11, 6).Style.Fill.BackgroundColor);
        }
        finally
        {
            if (File.Exists(outPath)) File.Delete(outPath);
        }
    }

    [Fact]
    public void FlatSemesterMultiSubjectImport_ImportsAllSubjectsUsesFileCreditsWithoutMutatingCatalog()
    {
        var tempFile = Path.Combine(Path.GetTempPath(), $"sctccd_flat_sem_{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("Sheet1");
                string[] headers =
                [
                    "Mã SV", "Họ đệm", "Tên", "Ngày sinh", "Giới tính", "Lớp học",
                    "Mã môn", "Tên môn", "Nhóm học phần", "Số ĐVHT", "Niên học", "Học kì",
                    "TBKT", "Thi lần 1", "Thi lần 2", "TKM1", "TKM2", "TKM"
                ];
                for (int c = 0; c < headers.Length; c++)
                    ws.Cell(1, c + 1).Value = headers[c];

                object?[][] rowsData =
                [
                    ["TC03K29B01", "Hồ Văn", "Chắn", "12/09/1995", "Nam", "TCKTDNBK29", "CS-AV", "Ngoại ngữ (Anh văn)", "TCKTDNBK29", 4, "2025-2026", 1, 6, 5.5, null, 5.7, null, 5.7],
                    ["TC03K29B01", "Hồ Văn", "Chắn", "12/09/1995", "Nam", "TCKTDNBK29", "CS-GDTC", "Giáo dục thể chất", "TCKTDNBK29", 1, "2025-2026", 1, 8.4, 8, null, 8.2, null, 8.2],
                    ["TC03K29B01", "Hồ Văn", "Chắn", "12/09/1995", "Nam", "TCKTDNBK29", "CS-PL", "Pháp luật", "TCKTDNBK29", 1, "2025-2026", 1, 7.7, 7.5, null, 7.6, null, 7.6],
                    ["TC03K29B01", "Hồ Văn", "Chắn", "12/09/1995", "Nam", "TCKTDNBK29", "CS-TH", "Tin học", "TCKTDNBK29", 2, "2025-2026", 1, 6, 0, 5.5, 2.4, 5.7, 5.7],
                    ["TC03K29B01", "Hồ Văn", "Chắn", "12/09/1995", "Nam", "TCKTDNBK29", "KT-LTTC1", "Lý thuyết tài chính", "TCKTDNBK29", 2, "2025-2026", 1, 7.8, 7, null, 7.3, null, 7.3],
                    ["TC03K29B01", "Hồ Văn", "Chắn", "12/09/1995", "Nam", "TCKTDNBK29", "KT-MKTCB", "Marketing căn bản", "TCKTDNBK29", 2, "2025-2026", 1, 7.2, 7.5, null, 7.4, null, 7.4]
                ];

                for (int r = 0; r < rowsData.Length; r++)
                {
                    for (int c = 0; c < rowsData[r].Length; c++)
                    {
                        var val = rowsData[r][c];
                        if (val is int iv) ws.Cell(r + 2, c + 1).Value = iv;
                        else if (val is double dv) ws.Cell(r + 2, c + 1).Value = dv;
                        else if (val is string sv) ws.Cell(r + 2, c + 1).Value = sv;
                    }
                }
                wb.SaveAs(tempFile);
            }

            // Kiểm tra PeekSuggestedSubjectInfo nhận diện là bảng điểm 1 kỳ nhiều môn
            var peek = ExcelImportService.PeekSuggestedSubjectInfo(tempFile);
            Assert.True(peek.IsMultiSheet);
            Assert.Contains("6 môn", peek.Name);

            // Danh mục chung có CS-AV = 3 TC -> khi import file có Số ĐVHT = 4 thì lớp dùng 4, còn Danh mục vẫn giữ nguyên 3!
            var workspace = new CohortWorkspace();
            workspace.SubjectCatalog.Add(new SubjectCatalogItem
            {
                SubjectCode = "CS-AV",
                Name = "Ngoại ngữ (Anh văn)",
                Credits = 3
            });

            var importer = new ExcelImportService();
            var summary = importer.ImportFiles(workspace, [tempFile], "Học kỳ 1 (Năm thứ 1)");

            Assert.Single(workspace.Classes);
            var sc = workspace.Classes[0];
            Assert.Equal(6, sc.Subjects.Count);
            Assert.Equal(6, summary.ImportedSubjects);
            Assert.Equal(6, summary.ImportedGradeRecords);

            // Kiểm tra Số ĐVHT áp dụng đúng cho từng môn của lớp
            Assert.Equal(4, sc.Subjects.First(s => s.SubjectCode == "CS-AV").Credits);
            Assert.Equal(1, sc.Subjects.First(s => s.SubjectCode == "CS-GDTC").Credits);
            Assert.Equal(1, sc.Subjects.First(s => s.SubjectCode == "CS-PL").Credits);
            Assert.Equal(2, sc.Subjects.First(s => s.SubjectCode == "CS-TH").Credits);
            Assert.Equal(2, sc.Subjects.First(s => s.SubjectCode == "KT-LTTC1").Credits);
            Assert.Equal(2, sc.Subjects.First(s => s.SubjectCode == "KT-MKTCB").Credits);

            // Danh mục Môn học trong database KHÔNG bị thay đổi!
            Assert.Equal(3, workspace.SubjectCatalog.First(c => c.SubjectCode == "CS-AV").Credits);

            // Kiểm tra điểm thi lần 2 của môn Tin học (CS-TH)
            var gTh = sc.Subjects.First(s => s.SubjectCode == "CS-TH").Grades.Single();
            Assert.Equal(6.0, gTh.TestAverage);
            Assert.Equal(0.0, gTh.Exam1);
            Assert.Equal(5.5, gTh.Exam2);
            Assert.Equal(2.4, gTh.Summary1);
            Assert.Equal(5.7, gTh.Summary2);
        }
        finally
        {
            if (File.Exists(tempFile)) File.Delete(tempFile);
        }
    }

    [Fact]
    public void PrintLayoutOptions_SupportsDefaultsEqualizeAndReset()
    {
        var dt = new System.Data.DataTable();
        dt.Columns.Add("TT");
        dt.Columns.Add("Mã SV");
        dt.Columns.Add("Hộ khẩu thường trú");
        dt.Columns.Add("Ghi chú");

        var doc = new GeneratedReportDocument { Table = dt, IsLandscape = true };
        var opts = PrintLayoutOptions.CreateDefault(doc);

        Assert.True(opts.IsLandscape);
        Assert.Equal(0.55, opts.GetColumnWeight(0, "TT"));
        Assert.Equal(1.45, opts.GetColumnWeight(1, "Mã SV"));
        Assert.Equal(2.1, opts.GetColumnWeight(2, "Hộ khẩu thường trú"));
        Assert.Equal(1.0, opts.GetColumnWeight(3, "Ghi chú"));

        opts.EqualizeColumnWeights(4);
        Assert.Equal(1.0, opts.GetColumnWeight(0, "TT"));
        Assert.Equal(1.0, opts.GetColumnWeight(2, "Hộ khẩu thường trú"));

        opts.IsLandscape = false;
        opts.ColumnVisible[3] = false;
        Assert.False(opts.IsColumnVisible(3));

        opts.ResetToDefaults(doc);
        Assert.True(opts.IsLandscape);
        Assert.True(opts.IsColumnVisible(3));
        Assert.Equal(2.1, opts.GetColumnWeight(2, "Hộ khẩu thường trú"));
    }

    [Fact]
    public void SqlRealtimeSync_FiltersSelfEchoAndStaleVersionsAndSchemaHasBrokerSignal()
    {
        // Self-echo từ chính PC A -> bỏ qua
        Assert.False(SqlRealtimeSyncService.ShouldProcessRemoteSignal(
            previousVersion: 5,
            incomingVersion: 6,
            incomingClientId: "PC-A_12345678",
            localClientId: "PC-A_12345678"));

        // Phiên bản cũ hoặc trùng -> bỏ qua
        Assert.False(SqlRealtimeSyncService.ShouldProcessRemoteSignal(
            previousVersion: 5,
            incomingVersion: 5,
            incomingClientId: "PC-B_87654321",
            localClientId: "PC-A_12345678"));
        Assert.False(SqlRealtimeSyncService.ShouldProcessRemoteSignal(
            previousVersion: 5,
            incomingVersion: 4,
            incomingClientId: "PC-B_87654321",
            localClientId: "PC-A_12345678"));

        // Thay đổi thật từ PC B có version mới -> xử lý & cập nhật ngay
        Assert.True(SqlRealtimeSyncService.ShouldProcessRemoteSignal(
            previousVersion: 5,
            incomingVersion: 6,
            incomingClientId: "PC-B_87654321",
            localClientId: "PC-A_12345678"));

        // Mỗi instance có ClientInstanceId khác nhau & không rỗng
        var s1 = new SqlServerStorageService();
        var s2 = new SqlServerStorageService();
        Assert.False(string.IsNullOrWhiteSpace(s1.ClientInstanceId));
        Assert.NotEqual(s1.ClientInstanceId, s2.ClientInstanceId);

        // Script khởi tạo SSMS 2022 phải có bảng tín hiệu & bật Service Broker
        var script = SqlServerStorageService.GetInitScriptContent();
        Assert.Contains("dbo.WorkspaceChangeSignal", script);
        Assert.Contains("ENABLE_BROKER", script);
    }

    [Fact]
    public void SqlSecretProtector_EncryptsRoundTripsAndAutoRestoresOnStartup()
    {
        const string secret = "MatKhauSql!@#2026";
        var enc1 = SqlSecretProtector.Protect(secret);
        var enc2 = SqlSecretProtector.Protect(secret);

        Assert.False(string.IsNullOrWhiteSpace(enc1));
        Assert.NotEqual(secret, enc1);
        Assert.NotEqual(enc1, enc2); // Random IV mỗi lần mã hóa
        Assert.Equal(secret, SqlSecretProtector.Unprotect(enc1));
        Assert.Equal(secret, SqlSecretProtector.Unprotect(enc2));
        Assert.Equal(string.Empty, SqlSecretProtector.Unprotect("invalid-base64!!!"));
        Assert.Equal(string.Empty, SqlSecretProtector.Protect(string.Empty));

        var tempDir = Path.Combine(Path.GetTempPath(), $"sctccd_sqlpwd_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);
        try
        {
            var settingsPath = Path.Combine(tempDir, "settings.json");
            var wsPath = Path.Combine(tempDir, "ws.json");

            var settingsSvc = new AppSettingsService(settingsPath);
            settingsSvc.Current.StorageMode = "SqlServer";
            settingsSvc.Current.SqlUseWindowsAuth = false;
            settingsSvc.Current.SqlUsername = "sa";
            settingsSvc.Current.SqlEncryptedPassword = enc1;
            settingsSvc.Save();

            // Mở lại phiên mới: mật khẩu phải được tự động khôi phục mà không cần nhập lại
            var reloadedSettings = new AppSettingsService(settingsPath);
            reloadedSettings.Load();
            var shell = new AppShellController(reloadedSettings, new WorkspaceStorageService(wsPath));
            Assert.Equal(secret, shell.SqlStorageService.RuntimeSqlPassword);
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public void ExportCombinedClassRetakeSummary_GroupsAllSubjectsIntoSingle4ColSheet()
    {
        var sc = new SchoolClass
        {
            Name = "Trung cấp Kế toán doanh nghiệp A",
            ClassCode = "TCKTDNAK29",
            CohortLabel = "Khóa 29",
            AcademicYears = "2025 - 2027"
        };
        var s1 = new StudentProfile { StudentCode = "SV01", FirstName = "Hồ Văn", LastName = "Dương", BirthDate = "12/07/2004" };
        var s2 = new StudentProfile { StudentCode = "SV02", FirstName = "Nguyễn Thị", LastName = "Lan", BirthDate = "05/03/2005" };
        var s3 = new StudentProfile { StudentCode = "SV03", FirstName = "Trần Minh", LastName = "An", BirthDate = "20/11/2005" };
        sc.Students.AddRange([s1, s2, s3]);

        var subKy1NoRetake = new SubjectModule { Name = "Giáo dục công dân", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 2 };
        var sub1 = new SubjectModule { Name = "Tin học", Semester = "Học kỳ 2 (Năm thứ 1)", Credits = 2 };
        var sub2 = new SubjectModule { Name = "Cơ sở dữ liệu", Semester = "Học kỳ 2 (Năm thứ 1)", Credits = 4 };
        var subKy3 = new SubjectModule { Name = "Lập trình Web", Semester = "Học kỳ 3 (HK1 - Năm thứ 2)", Credits = 3 };
        subKy1NoRetake.Grades.Add(new StudentSubjectGrade { StudentCode = "SV01", TestAverage = 8.0, Exam1 = 8.0, Summary1 = 8.0 });
        sub1.Grades.Add(new StudentSubjectGrade { StudentCode = "SV01", TestAverage = 4.0 });
        sub2.Grades.Add(new StudentSubjectGrade { StudentCode = "SV02", TestAverage = 6.0, Exam1 = 3.5, Summary1 = 4.5 });
        subKy3.Grades.Add(new StudentSubjectGrade { StudentCode = "SV03", TestAverage = 4.5 });
        sc.Subjects.AddRange([subKy1NoRetake, sub1, sub2, subKy3]);

        var standalonePath = Path.Combine(Path.GetTempPath(), $"sctccd_comb_rt_{Guid.NewGuid():N}.xlsx");
        var multiPath = Path.Combine(Path.GetTempPath(), $"sctccd_multi_comb_{Guid.NewGuid():N}.xlsx");
        try
        {
            // Kỳ 1 không có ai thi lại (List rỗng) -> KHÔNG tạo sheet "Kỳ 1", chỉ tạo "Kỳ 2" và "Kỳ 3"!
            var groups = new List<(SubjectModule, List<StudentProfile>)>
            {
                (subKy1NoRetake, []),
                (sub1, [s1, s2]),
                (sub2, [s3]),
                (subKy3, [s3])
            };
            BuiltInReportEngine.ExportCombinedClassRetakeSummaryWorkbook(sc, groups, standalonePath);

            using (var wb = new XLWorkbook(standalonePath))
            {
                Assert.Equal(2, wb.Worksheets.Count);
                Assert.False(wb.Worksheets.Contains("Kỳ 1"));
                Assert.Equal("Kỳ 2", wb.Worksheet(1).Name);
                Assert.Equal("Kỳ 3", wb.Worksheet(2).Name);

                var ws = wb.Worksheet("Kỳ 2");
                Assert.StartsWith("DANH SÁCH SINH VIÊN THI LẠI ", ws.Cell(2, 1).GetString());
                Assert.True(ws.Cell(2, 1).Style.Alignment.WrapText);
                Assert.Equal("LỚP TRUNG CẤP KẾ TOÁN DOANH NGHIỆP A (KHÓA 29)", ws.Cell(3, 1).GetString());
                Assert.True(ws.Cell(3, 1).Style.Alignment.WrapText);
                Assert.True(ws.Column(5).Width >= 18);

                // Môn 1 header + 2 học viên (đúng định dạng "Tên môn (TC)" in đậm nghiêng như Ảnh 2)
                Assert.Equal("Tin học (2)", ws.Cell(5, 1).GetString());
                Assert.True(ws.Cell(5, 1).Style.Font.Bold);
                Assert.True(ws.Cell(5, 1).Style.Font.Italic);
                Assert.Equal(1, (int)ws.Cell(6, 1).GetDouble());
                Assert.Equal("Hồ Văn", ws.Cell(6, 2).GetString());
                Assert.Equal("Dương", ws.Cell(6, 3).GetString());
                Assert.Equal("12/07/2004", ws.Cell(6, 4).GetString());
                Assert.Equal(2, (int)ws.Cell(7, 1).GetDouble());
                Assert.Equal("Lan", ws.Cell(7, 3).GetString());

                // Môn 2 header + 1 học viên
                Assert.Equal("Cơ sở dữ liệu (4)", ws.Cell(8, 1).GetString());
                Assert.Equal(1, (int)ws.Cell(9, 1).GetDouble());
                Assert.Equal("An", ws.Cell(9, 3).GetString());

                // Khối chữ ký cuối trang trên Sheet Kỳ 2 (dòng 10, 11, và dòng 15 sau 3 dòng trống)
                Assert.Equal("KT. TRƯỞNG PHÒNG ĐÀO TẠO", ws.Cell(10, 4).GetString());
                Assert.Equal("PHÓ TRƯỞNG PHÒNG", ws.Cell(11, 4).GetString());
                Assert.Equal("Hoàng Bích Thủy", ws.Cell(15, 4).GetString());

                // Sheet Kỳ 3
                var ws3 = wb.Worksheet("Kỳ 3");
                Assert.Equal("Lập trình Web (3)", ws3.Cell(5, 1).GetString());
                Assert.Equal(1, (int)ws3.Cell(6, 1).GetDouble());
                Assert.Equal("An", ws3.Cell(6, 3).GetString());
                Assert.Equal("KT. TRƯỞNG PHÒNG ĐÀO TẠO", ws3.Cell(7, 4).GetString());
                Assert.Equal("PHÓ TRƯỞNG PHÒNG", ws3.Cell(8, 4).GetString());
                Assert.Equal("Hoàng Bích Thủy", ws3.Cell(12, 4).GetString());
            }

            // Xuất kèm trong file Tổng hợp kỳ với tùy chọn bỏ tích s1 ở môn Tin học
            var excluded = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                GradeCalculator.BuildRetakeCandidateKey(sub1.Id, s1.StudentCode)
            };
            BuiltInReportEngine.ExportMultiSemesterSynthesisWorkbook(
                sc,
                ["Học kỳ 2 (Năm thứ 1)"],
                new AppSettings(),
                multiPath,
                includeCombinedRetakeSummarySheet: true,
                excludedRetakeKeys: excluded);

            using (var mwb = new XLWorkbook(multiPath))
            {
                Assert.Equal(2, mwb.Worksheets.Count);
                Assert.Equal("Kỳ 2", mwb.Worksheet(1).Name);
                var th = mwb.Worksheet("TH_ThiLai");
                Assert.Equal("Cơ sở dữ liệu (4)", th.Cell(5, 1).GetString());
                Assert.Equal("Lan", th.Cell(6, 3).GetString());
            }
        }
        finally
        {
            if (File.Exists(standalonePath)) File.Delete(standalonePath);
            if (File.Exists(multiPath)) File.Delete(multiPath);
        }
    }

    [Fact]
    public void AutoSyncWarning_SurfacesInStorageBadgeAndSurvivesClearBusyWhenSqlSyncSkipped()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), $"sctccd_syncwarn_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);
        try
        {
            var settingsPath = Path.Combine(tempDir, "settings.json");
            var wsPath = Path.Combine(tempDir, "ws.json");

            var settingsSvc = new AppSettingsService(settingsPath);
            settingsSvc.Current.StorageMode = "SqlServer";
            settingsSvc.Current.SqlUseWindowsAuth = false;
            settingsSvc.Current.SqlUsername = "sa";
            settingsSvc.Current.SqlEncryptedPassword = string.Empty;
            settingsSvc.Save();

            var shell = new AppShellController(settingsSvc, new WorkspaceStorageService(wsPath))
            {
                IsInspectMode = false
            };

            shell.SaveWorkspace(allClassesDirty: true);
            Assert.True(shell.HasSqlSyncError);
            Assert.Equal("⚠️ SQL: Chưa đồng bộ", shell.StorageModeSummary);

            // ClearBusy (ví dụ sau khi BulkImport kết thúc) không được phép nuốt mất cảnh báo SQL!
            shell.ClearBusy("Đã nạp hàng loạt 1 tệp.");
            Assert.Contains("Đã nạp hàng loạt 1 tệp.", shell.StatusText);
            Assert.Contains("Thiếu mật khẩu SQL Login", shell.StatusText);
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public void FlatSemesterPreviewAndRetakeDropoutExclusion_WorkCorrectly()
    {
        // 1. Kiểm tra PeekFlatSemesterSubjects trả đủ danh sách môn & tín chỉ + flatSubjectOverrides không sửa Danh mục
        var tempFile = Path.Combine(Path.GetTempPath(), $"sctccd_flat_peek_{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("Sheet1");
                string[] headers = ["Mã SV", "Họ đệm", "Tên", "Lớp học", "Mã môn", "Tên môn", "Số ĐVHT", "Học kì", "TBKT", "Thi lần 1", "TKM1"];
                for (int c = 0; c < headers.Length; c++)
                    ws.Cell(1, c + 1).Value = headers[c];

                object[][] data =
                [
                    ["SV01", "Nguyễn", "An", "TCKTDNBK29", "CS-AV", "Ngoại ngữ", 4, 1, 7.0, 8.0, 7.6],
                    ["SV02", "Trần", "Bình", "TCKTDNBK29", "CS-AV", "Ngoại ngữ", 4, 1, 6.0, 7.0, 6.6],
                    ["SV01", "Nguyễn", "An", "TCKTDNBK29", "CS-PL", "Pháp luật", 1, 1, 8.0, 8.0, 8.0]
                ];
                for (int r = 0; r < data.Length; r++)
                {
                    for (int c = 0; c < data[r].Length; c++)
                    {
                        if (data[r][c] is int iv) ws.Cell(r + 2, c + 1).Value = iv;
                        else if (data[r][c] is double dv) ws.Cell(r + 2, c + 1).Value = dv;
                        else ws.Cell(r + 2, c + 1).Value = data[r][c].ToString()!;
                    }
                }
                wb.SaveAs(tempFile);
            }

            var previews = ExcelImportService.PeekFlatSemesterSubjects(tempFile);
            Assert.Equal(2, previews.Count);
            Assert.Equal("CS-AV", previews[0].SubjectCode);
            Assert.Equal("Ngoại ngữ", previews[0].SubjectName);
            Assert.Equal(4, previews[0].Credits);
            Assert.Equal(2, previews[0].GradeRowCount);
            Assert.Equal("CS-PL", previews[1].SubjectCode);
            Assert.Equal(1, previews[1].Credits);
            Assert.Equal(1, previews[1].GradeRowCount);

            var workspace = new CohortWorkspace();
            workspace.SubjectCatalog.Add(new SubjectCatalogItem { SubjectCode = "CS-AV", Name = "Ngoại ngữ", Credits = 3 });
            var full = Path.GetFullPath(tempFile);
            var overrides = new Dictionary<string, SubjectImportOverride>(StringComparer.OrdinalIgnoreCase)
            {
                [$"{full}|CS-AV"] = new SubjectImportOverride("Ngoại ngữ (Sửa)", "CS-AV", Credits: 5)
            };
            new ExcelImportService().ImportFiles(workspace, [full], "Học kỳ 1 (Năm thứ 1)", flatSubjectOverrides: overrides);

            var importedAv = workspace.Classes[0].Subjects.First(s => s.SubjectCode == "CS-AV");
            Assert.Equal("Ngoại ngữ (Sửa)", importedAv.Name);
            Assert.Equal(5, importedAv.Credits);
            Assert.Equal(3, workspace.SubjectCatalog.First(c => c.SubjectCode == "CS-AV").Credits);
        }
        finally
        {
            if (File.Exists(tempFile)) File.Delete(tempFile);
        }

        // 2. Kiểm tra loại trừ triệt để học viên bị flag nghỉ/bỏ học khỏi Danh sách Thi lại
        var sc = new SchoolClass { Name = "TC Kế toán B khóa 29" };
        var stActive = new StudentProfile { StudentCode = "SV1", FirstName = "A", LastName = "1" };
        var stDropSem = new StudentProfile { StudentCode = "SV2", FirstName = "B", LastName = "2", DropoutFromSemester = "Kỳ 3" };
        var stDropStatus = new StudentProfile { StudentCode = "SV3", FirstName = "C", LastName = "3", Status = "Nghỉ học" };
        var stDropNote = new StudentProfile { StudentCode = "SV4", FirstName = "D", LastName = "4", Note = "Bỏ học giữa kỳ" };
        var stDropGradeNote = new StudentProfile { StudentCode = "SV5", FirstName = "E", LastName = "5" };
        sc.Students.AddRange([stActive, stDropSem, stDropStatus, stDropNote, stDropGradeNote]);

        var sub = new SubjectModule { Name = "Kế toán máy", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 3 };
        sub.Grades.Add(new StudentSubjectGrade { StudentCode = "SV1", TestAverage = 6.0, Exam1 = 0.0, Summary1 = 2.4 });
        sub.Grades.Add(new StudentSubjectGrade { StudentCode = "SV2", TestAverage = 6.0, Exam1 = 0.0, Summary1 = 2.4 });
        sub.Grades.Add(new StudentSubjectGrade { StudentCode = "SV3", TestAverage = 6.0, Exam1 = 0.0, Summary1 = 2.4 });
        sub.Grades.Add(new StudentSubjectGrade { StudentCode = "SV4", TestAverage = 6.0, Exam1 = 0.0, Summary1 = 2.4 });
        sub.Grades.Add(new StudentSubjectGrade { StudentCode = "SV5", TestAverage = 6.0, Exam1 = 0.0, Summary1 = 2.4, Note = "Nghỉ học" });
        sc.Subjects.Add(sub);

        var candidates = GradeCalculator.BuildRetakeCandidatesForSubject(sc, sub);
        Assert.Single(candidates);
        Assert.Equal("SV1", candidates[0].Student.StudentCode);
    }

    [Fact]
    public void NeedsRetake_UsesAbsentBothExamsOrEffectiveTkmBelowFiveExcludingDropouts()
    {
        var active = new StudentProfile { StudentCode = "SV1", FirstName = "Nguyễn", LastName = "A" };
        var dropped = new StudentProfile { StudentCode = "SV2", FirstName = "Trần", LastName = "B", DropoutFromSemester = "Kỳ 2" };

        // 1. Vắng cả L1 và L2 (null/null có TBKT hoặc 0/null) -> THI LẠI
        var absentNull = new StudentSubjectGrade { StudentCode = "SV1", TestAverage = 7.0, Exam1 = null, Exam2 = null };
        Assert.True(GradeCalculator.IsAbsentBothExams(absentNull));
        Assert.True(GradeCalculator.NeedsRetake(absentNull, active));
        Assert.Contains("Vắng thi L1 & L2", GradeCalculator.GetRetakeReason(absentNull));

        var absentZero = new StudentSubjectGrade { StudentCode = "SV1", TestAverage = 6.0, Exam1 = 0, Exam2 = null, Summary1 = 2.4 };
        Assert.True(GradeCalculator.IsAbsentBothExams(absentZero));
        Assert.True(GradeCalculator.NeedsRetake(absentZero, active));

        // 2. Dòng điểm hoàn toàn trống (môn mới tạo chưa nhập điểm) -> KHÔNG thi lại
        var completelyBlank = new StudentSubjectGrade { StudentCode = "SV1" };
        Assert.False(GradeCalculator.IsAbsentBothExams(completelyBlank));
        Assert.False(GradeCalculator.NeedsRetake(completelyBlank, active));

        // 3. Thi L1 = 4.5 nhưng TKM L1 = 5.9 >= 5 -> ĐẠT (KHÔNG thi lại!)
        var lowExamButPassedTkm = new StudentSubjectGrade { StudentCode = "SV1", TestAverage = 8.0, Exam1 = 4.5, Summary1 = 5.9 };
        Assert.False(GradeCalculator.NeedsRetake(lowExamButPassedTkm, active));

        // 4. TKM L1 = 2.4 < 5, đã thi L2 và có TKM L2 = 5.7 >= 5 -> ĐẠT (dựa vào TKM L2!)
        var passedOnRetake = new StudentSubjectGrade { StudentCode = "SV1", TestAverage = 6.0, Exam1 = 0, Summary1 = 2.4, Exam2 = 5.5, Summary2 = 5.7 };
        Assert.False(GradeCalculator.NeedsRetake(passedOnRetake, active));

        // 5. Đã thi L2 nhưng TKM L2 = 4.6 < 5 -> THI LẠI (lý do ghi TKM L2 < 5)
        var failedOnRetake = new StudentSubjectGrade { StudentCode = "SV1", TestAverage = 5.0, Exam1 = 0, Summary1 = 2.0, Exam2 = 4.3, Summary2 = 4.6 };
        Assert.True(GradeCalculator.NeedsRetake(failedOnRetake, active));
        Assert.Contains("TKM L2 < 5", GradeCalculator.GetRetakeReason(failedOnRetake));

        // 6. Học viên bị Flag bỏ học -> luôn LOẠI TRỪ dù vắng cả L1 và L2
        Assert.False(GradeCalculator.NeedsRetake(absentZero, dropped));
    }

    [Fact]
    public void ExamPaperExportService_ExportsCorrectSheets_FillsRequiredFields_AndLeavesExamDayCellsBlank()
    {
        var sc = new SchoolClass
        {
            Name = "TC Nghiệp vụ Nhà hàng A - Khóa 29",
            ClassCode = "TCNVNHAK29",
            CohortLabel = "Khóa 29",
            AcademicYears = "2025 - 2027"
        };
        sc.Students.Add(new StudentProfile { StudentCode = "TC27K29A01", FirstName = "Y", LastName = "Biên", BirthDate = "10/09/2010" });
        sc.Students.Add(new StudentProfile { StudentCode = "TC27K29A02", FirstName = "Cao Thị", LastName = "Là", BirthDate = "19/12/1994" });
        sc.Students.Add(new StudentProfile { StudentCode = "TC27K29A03", FirstName = "Nguyễn", LastName = "Nghỉ", BirthDate = "01/01/2009", DropoutFromSemester = "Bỏ học từ Kỳ 1" });

        var settings = new AppSettings
        {
            GoverningBody = "ỦY BAN NHÂN DÂN TỈNH QUẢNG TRỊ",
            SchoolName = "TRƯỜNG CAO ĐẲNG KỸ THUẬT C - N NGHIỆP",
            ProvinceName = "Quảng Trị",
            TrainingHeadName = "Hoàng Bích Thủy"
        };

        var tempDir = Path.Combine(Path.GetTempPath(), $"sctccd_exampaper_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);
        try
        {
            // 1. Viết -> đúng 2 sheet: DS LÝ THUYẾT, TỔNG KẾT LT
            var writtenPath = Path.Combine(tempDir, "written.xlsx");
            var writtenReq = new ExamPaperSubjectRequest
            {
                SubjectCode = "PL",
                SubjectName = "Pháp luật",
                Credits = 1,
                Semester = "Học kỳ 2 (Năm thứ 1)",
                ExamType = ExamPaperType.Written,
                ExamDate = "Chiều 29/12/2026",
                ExamRoom = "Phòng 4.03"
            };
            ExamPaperExportService.ExportSubjectExamPaperWorkbook(sc, writtenReq, settings, writtenPath);
            using (var wb = new XLWorkbook(writtenPath))
            {
                Assert.Equal(["DS LÝ THUYẾT", "TỔNG KẾT LT"], wb.Worksheets.Select(w => w.Name).ToArray());

                var ds = wb.Worksheet("DS LÝ THUYẾT");
                Assert.Contains("Pháp luật", ds.Cell("B4").GetString());
                Assert.Contains("Chiều 29/12/2026", ds.Cell("B6").GetString());
                Assert.Contains("Phòng 4.03", ds.Cell("G6").GetString());
                Assert.Equal("TC27K29A01", ds.Cell("C10").GetString());
                Assert.Equal("TC27K29A02", ds.Cell("C11").GetString());
                Assert.NotEqual("TC27K29A03", ds.Cell("C12").GetString()); // Đã loại HV bỏ học
                Assert.True(string.IsNullOrEmpty(ds.Cell("G10").GetString())); // Số tờ giấy thi trống
                Assert.True(string.IsNullOrEmpty(ds.Cell("H10").GetString())); // Ký tên trống
                Assert.True(string.IsNullOrEmpty(ds.Cell("I10").GetString())); // Số phách trống

                var tk = wb.Worksheet("TỔNG KẾT LT");
                Assert.Contains("Pháp luật", tk.Cell("A7").GetString());
                Assert.Equal("Tên môn học/mô đun: Pháp luật - Số tín chỉ:", tk.Cell("A7").GetString().Trim()); // Để trống số tín chỉ
                Assert.Equal("Y", tk.Cell("B10").GetString());
                Assert.Equal("1", tk.Cell("E10").GetString()); // SBD điền theo TT
                Assert.Equal("2", tk.Cell("E11").GetString()); // SBD điền theo TT
                Assert.True(string.IsNullOrEmpty(tk.Cell("F10").GetString())); // Phách trống
                Assert.True(string.IsNullOrEmpty(tk.Cell("G10").GetString())); // Điểm thi trống
            }

            // 2. Thực hành -> đúng 2 sheet: TỔNG KẾT THỰC HÀNH, DS THI THỰC HÀNH
            var practicalPath = Path.Combine(tempDir, "practical.xlsx");
            var practicalReq = new ExamPaperSubjectRequest
            {
                SubjectCode = "NVB2",
                SubjectName = "Nghiệp vụ bàn 2",
                Credits = 3,
                Semester = "Học kỳ 1 (Năm thứ 1)",
                ExamType = ExamPaperType.Practical,
                ExamDate = "Chiều 28/12/2026",
                ExamRoom = "Phòng TH"
            };
            ExamPaperExportService.ExportSubjectExamPaperWorkbook(sc, practicalReq, settings, practicalPath);
            using (var wb = new XLWorkbook(practicalPath))
            {
                Assert.Equal(["TỔNG KẾT THỰC HÀNH", "DS THI THỰC HÀNH"], wb.Worksheets.Select(w => w.Name).ToArray());

                var tkTh = wb.Worksheet("TỔNG KẾT THỰC HÀNH");
                Assert.Equal("Tên môn học/mô đun: Nghiệp vụ bàn 2 - Số tín chỉ:", tkTh.Cell("A6").GetString().Trim());
                Assert.Equal("1", tkTh.Cell("E8").GetString());
                Assert.Equal("2", tkTh.Cell("E9").GetString());
                Assert.True(string.IsNullOrEmpty(tkTh.Cell("F8").GetString())); // Điểm thi trống

                var dsTh = wb.Worksheet("DS THI THỰC HÀNH");
                Assert.Contains("Nghiệp vụ bàn 2", dsTh.Cell("B4").GetString());
                Assert.Contains("Chiều 28/12/2026", dsTh.Cell("B6").GetString());
                Assert.Contains("Phòng TH", dsTh.Cell("G6").GetString());
                Assert.True(string.IsNullOrEmpty(dsTh.Cell("G9").GetString())); // Đề số trống
                Assert.True(string.IsNullOrEmpty(dsTh.Cell("I9").GetString())); // Điểm Số trống
                Assert.True(string.IsNullOrEmpty(dsTh.Cell("J9").GetString())); // Điểm Chữ trống
            }

            // 3. Tiếng Anh -> đúng 4 sheet: DS LÝ THUYẾT, TỔNG KẾT LT, PHIẾU TỔNG HỢP English, DS HS English
            var englishPath = Path.Combine(tempDir, "english.xlsx");
            var englishReq = new ExamPaperSubjectRequest
            {
                SubjectCode = "TA",
                SubjectName = "Tiếng Anh chuyên ngành",
                Credits = 4,
                Semester = "Học kỳ 2 (Năm thứ 1)",
                ExamType = ExamPaperType.English,
                ExamDate = "Sáng 31/12/2026",
                ExamRoom = "Phòng 4.03"
            };
            ExamPaperExportService.ExportSubjectExamPaperWorkbook(sc, englishReq, settings, englishPath);
            using (var wb = new XLWorkbook(englishPath))
            {
                Assert.Equal(
                    ["DS LÝ THUYẾT", "TỔNG KẾT LT", "PHIẾU TỔNG HỢP English", "DS HS English"],
                    wb.Worksheets.Select(w => w.Name).ToArray());

                var dsEn = wb.Worksheet("DS HS English");
                Assert.Contains("Tiếng Anh chuyên ngành (phần Vấn đáp)", dsEn.Cell("B4").GetString());
                Assert.Contains("Sáng 31/12/2026", dsEn.Cell("B6").GetString());
                Assert.Contains("Phòng 4.03", dsEn.Cell("G6").GetString());
                Assert.True(string.IsNullOrEmpty(dsEn.Cell("I10").GetString()));

                var sumEn = wb.Worksheet("PHIẾU TỔNG HỢP English");
                Assert.True(string.IsNullOrEmpty(sumEn.Cell("G11").GetString())); // Viết trống
                Assert.True(string.IsNullOrEmpty(sumEn.Cell("H11").GetString())); // Vấn đáp trống
                Assert.True(string.IsNullOrEmpty(sumEn.Cell("I11").GetString())); // Tổng trống
            }
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public void ExamPaperExportService_ExportsOneWorkbookPerSubject_InDirectory()
    {
        var sc = new SchoolClass { Name = "TC Điện A", ClassCode = "TCDAK29", AcademicYears = "2025 - 2027" };
        sc.Students.Add(new StudentProfile { StudentCode = "SV01", FirstName = "Nguyễn", LastName = "An", BirthDate = "01/01/2008" });

        var tempDir = Path.Combine(Path.GetTempPath(), $"sctccd_exampaper_multi_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);
        try
        {
            var requests = new List<ExamPaperSubjectRequest>
            {
                new() { SubjectName = "Vẽ kỹ thuật", Credits = 2, Semester = "Học kỳ 1 (Năm thứ 1)", ExamType = ExamPaperType.Written },
                new() { SubjectName = "Tiếng Anh", Credits = 4, Semester = "Học kỳ 1 (Năm thứ 1)", ExamType = ExamPaperType.English }
            };

            var files = ExamPaperExportService.ExportMultipleExamPaperWorkbooks(sc, requests, new AppSettings(), tempDir);
            Assert.Equal(2, files.Count);
            Assert.All(files, f => Assert.True(File.Exists(f)));

            using var wb1 = new XLWorkbook(files[0]);
            Assert.Equal(2, wb1.Worksheets.Count);
            using var wb2 = new XLWorkbook(files[1]);
            Assert.Equal(4, wb2.Worksheets.Count);
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public void InitSqlScript_ContainsExamRoomsAndSchedulesTables()
    {
        var script = SqlServerStorageService.GetInitScriptContent();
        Assert.Contains("dbo.ExamRooms", script);
        Assert.Contains("dbo.ExamPaperSchedules", script);
        Assert.Contains("IsLocked", script);
    }

    [Fact]
    public void ExamPaperExportService_BuildPrintableDocuments_MatchesExcelStructure()
    {
        var sc = new SchoolClass { Name = "TC Du lịch A", ClassCode = "TCDLA29", AcademicYears = "2025 - 2027" };
        sc.Students.Add(new StudentProfile { StudentCode = "SV01", FirstName = "Lê", LastName = "Minh", BirthDate = "01/02/2008" });

        var req = new ExamPaperSubjectRequest
        {
            SubjectName = "Tiếng Anh",
            Semester = "Học kỳ 2 (Năm thứ 1)",
            ExamType = ExamPaperType.English,
            ExamDate = "Sáng 24/12/2026",
            ExamRoom = "Phòng 4.03"
        };

        var docs = ExamPaperExportService.BuildPrintableDocuments(sc, req, new AppSettings());
        Assert.Equal(4, docs.Count);

        var dsLt = docs.First(d => d.SheetName == ExamPaperExportService.SheetDsLyThuyet).Document;
        Assert.Equal(ExamPaperExportService.SheetDsLyThuyet, dsLt.ExamPaperSheetKind);
        Assert.Equal(3, dsLt.InfoPairs.Count);
        Assert.Contains("Sáng 24/12/2026", dsLt.InfoPairs[2].Left);
        Assert.Contains("Phòng 4.03", dsLt.InfoPairs[2].Right);

        var dsEn = docs.First(d => d.SheetName == ExamPaperExportService.SheetDsHsEnglish).Document;
        Assert.Equal(2, dsEn.SecondarySignatureRow.Count);
        Assert.Equal("TRƯỞNG KHOA", dsEn.RightAlignedFinalSignature);
        Assert.Contains("(phần Vấn đáp)", dsEn.InfoPairs[0].Left);
    }

    [Fact]
    public void ExcelImport_SkipsLockedGradeRows_DuringBulkImport()
    {
        var tempFile = Path.Combine(Path.GetTempPath(), $"sctccd_locked_import_{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("BangDiem");
                string[] headers =
                [
                    "Mã SV", "Họ đệm", "Tên", "Ngày sinh", "Giới tính", "Lớp học",
                    "Mã môn", "Tên môn", "Nhóm học phần", "Số ĐVHT", "Niên học", "Học kì",
                    "TBKT", "Thi lần 1", "Thi lần 2", "TKM1", "TKM2", "TKM"
                ];
                for (int c = 0; c < headers.Length; c++)
                    ws.Cell(1, c + 1).Value = headers[c];

                // Dòng 2: HV đã khóa -> không được ghi đè!
                ws.Cell(2, 1).Value = "SV_LOCK";
                ws.Cell(2, 2).Value = "Nguyễn";
                ws.Cell(2, 3).Value = "Khóa";
                ws.Cell(2, 4).Value = "01/01/2008";
                ws.Cell(2, 5).Value = "Nam";
                ws.Cell(2, 6).Value = "TC_TEST_K29";
                ws.Cell(2, 7).Value = "MH01";
                ws.Cell(2, 8).Value = "Pháp luật";
                ws.Cell(2, 10).Value = 2;
                ws.Cell(2, 12).Value = 1;
                ws.Cell(2, 13).Value = 2.0; // Điểm mới rất thấp trong file import
                ws.Cell(2, 14).Value = 1.5;
                ws.Cell(2, 16).Value = 1.7;

                // Dòng 3: HV không khóa -> được cập nhật bình thường
                ws.Cell(3, 1).Value = "SV_OPEN";
                ws.Cell(3, 2).Value = "Trần";
                ws.Cell(3, 3).Value = "Mở";
                ws.Cell(3, 4).Value = "02/02/2008";
                ws.Cell(3, 5).Value = "Nữ";
                ws.Cell(3, 6).Value = "TC_TEST_K29";
                ws.Cell(3, 7).Value = "MH01";
                ws.Cell(3, 8).Value = "Pháp luật";
                ws.Cell(3, 10).Value = 2;
                ws.Cell(3, 12).Value = 1;
                ws.Cell(3, 13).Value = 8.0;
                ws.Cell(3, 14).Value = 7.5;
                ws.Cell(3, 16).Value = 7.7;

                wb.SaveAs(tempFile);
            }

            var wsData = new CohortWorkspace();
            var cls = new SchoolClass { Name = "TC_TEST_K29", ClassCode = "TC_TEST_K29" };
            var sub = new SubjectModule { SubjectCode = "MH01", Name = "Pháp luật", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 2 };
            sub.Grades.Add(new StudentSubjectGrade
            {
                StudentCode = "SV_LOCK",
                TestAverage = 8.5,
                Exam1 = 9.0,
                Summary1 = 8.8,
                IsLocked = true
            });
            cls.Students.Add(new StudentProfile { StudentCode = "SV_LOCK", FirstName = "Nguyễn", LastName = "Khóa" });
            cls.Students.Add(new StudentProfile { StudentCode = "SV_OPEN", FirstName = "Trần", LastName = "Mở" });
            cls.Subjects.Add(sub);
            wsData.Classes.Add(cls);

            new ExcelImportService().ImportFiles(wsData, [tempFile], "Học kỳ 1 (Năm thứ 1)");

            var lockedGrade = sub.Grades.First(g => g.StudentCode == "SV_LOCK");
            Assert.True(lockedGrade.IsLocked);
            Assert.Equal(8.5, lockedGrade.TestAverage);
            Assert.Equal(9.0, lockedGrade.Exam1);
            Assert.Equal(8.8, lockedGrade.Summary1);

            var openGrade = sub.Grades.First(g => g.StudentCode == "SV_OPEN");
            Assert.False(openGrade.IsLocked);
            Assert.Equal(8.0, openGrade.TestAverage);
            Assert.Equal(7.5, openGrade.Exam1);
        }
        finally
        {
            if (File.Exists(tempFile)) File.Delete(tempFile);
        }
    }

    [Fact]
    public void ExportRetakeStudyListWorkbook_CreatesOneSheetPerNonEmptySemester_WithRomanSubjectGroups()
    {
        var sc = new SchoolClass
        {
            Name = "TC Chế biến món ăn E",
            ClassCode = "TCCBMAE29",
            CohortLabel = "Khóa 29",
            AcademicYears = "2025 - 2027"
        };
        var s1 = new StudentProfile { StudentCode = "SV01", FirstName = "Hồ Văn", LastName = "Huân", BirthDate = "03/01/2010" };
        var s2 = new StudentProfile { StudentCode = "SV02", FirstName = "Hồ Văn", LastName = "Na", BirthDate = "11/10/2010" };

        var subKy1Empty = new SubjectModule { Name = "Môn trống", Semester = "Học kỳ 1 (Năm thứ 1)" };
        var subKy2A = new SubjectModule { Name = "Giáo dục thể chất", Semester = "Học kỳ 2 (Năm thứ 1)" };
        var subKy2B = new SubjectModule { Name = "Tin học", Semester = "Học kỳ 2 (Năm thứ 1)" };
        var subKy3 = new SubjectModule { Name = "Pháp luật", Semester = "Học kỳ 3 (HK1 - Năm thứ 2)" };

        var groups = new List<(SubjectModule, List<StudentProfile>)>
        {
            (subKy1Empty, []),
            (subKy2A, [s1, s2]),
            (subKy2B, [s2]),
            (subKy3, [s1])
        };

        var settings = new AppSettings { TrainingHeadName = "TS. Hoàng Bích Thủy" };
        var tempFile = Path.Combine(Path.GetTempPath(), $"sctccd_retakestudy_{Guid.NewGuid():N}.xlsx");
        try
        {
            BuiltInReportEngine.ExportRetakeStudyListWorkbook(sc, groups, tempFile, settings);
            using var wb = new XLWorkbook(tempFile);
            Assert.Equal(["Kỳ 2", "Kỳ 3"], wb.Worksheets.Select(w => w.Name).ToArray());

            var ws2 = wb.Worksheet("Kỳ 2");
            Assert.Equal("DANH SÁCH HỌC SINH HỌC LẠI  (HK2-NĂM THỨ 1)", ws2.Cell("A1").GetString());
            Assert.Equal("TC Chế biến món ăn E - Khóa 29", ws2.Cell("A2").GetString());
            Assert.Equal("TT", ws2.Cell("A3").GetString());
            Assert.Equal("Họ và tên", ws2.Cell("B3").GetString());
            Assert.Equal("Ngày sinh", ws2.Cell("D3").GetString());
            Assert.Equal("ĐTB", ws2.Cell("E3").GetString());
            Assert.Equal("Ghi chú", ws2.Cell("F3").GetString());

            Assert.Equal("I", ws2.Cell("A4").GetString());
            Assert.Equal("Giáo dục thể chất", ws2.Cell("B4").GetString());
            Assert.Equal("1", ws2.Cell("A5").GetString());
            Assert.Equal("Hồ Văn", ws2.Cell("B5").GetString());
            Assert.Equal("Huân", ws2.Cell("C5").GetString());
            Assert.Equal("03/01/2010", ws2.Cell("D5").GetString());
            Assert.True(string.IsNullOrEmpty(ws2.Cell("E5").GetString()));
            Assert.True(string.IsNullOrEmpty(ws2.Cell("F5").GetString()));

            Assert.Equal("II", ws2.Cell("A7").GetString());
            Assert.Equal("Tin học", ws2.Cell("B7").GetString());

            Assert.Equal("KT. TRƯỞNG PHÒNG ĐÀO TẠO", ws2.Cell("D9").GetString());
            Assert.Equal("PHÓ TRƯỞNG PHÒNG", ws2.Cell("D10").GetString());
            Assert.Equal("Hoàng Bích Thủy", ws2.Cell("D15").GetString());

            var docs = BuiltInReportEngine.BuildRetakeStudyPrintableDocuments(sc, groups, settings);
            Assert.Equal(2, docs.Count);
            Assert.Equal("Kỳ 2", docs[0].SemesterTab);
            Assert.Equal("Kỳ 3", docs[1].SemesterTab);
            Assert.Equal("DANH SÁCH HỌC SINH HỌC LẠI  (HK1-NĂM THỨ 2)", docs[1].Document.ReportTitle);
            Assert.True(ws2.PageSetup.CenterHorizontally);
        }
        finally
        {
            if (File.Exists(tempFile)) File.Delete(tempFile);
        }
    }

    [Fact]
    public void ExportMultiClassRetakeSingleSheet_CombinesMultipleClassesIntoOneSheet_WithSemesterTagsAndCenterHorizontally()
    {
        var scE = new SchoolClass
        {
            Name = "TC Chế biến món ăn E",
            ClassCode = "TCCBMAE29",
            CohortLabel = "Khóa 29"
        };
        var sE1 = new StudentProfile { StudentCode = "E01", FirstName = "Hồ Văn", LastName = "Huân", BirthDate = "03/01/2010" };
        var subE1 = new SubjectModule { Name = "Giáo dục thể chất", Semester = "Học kỳ 1 (Năm thứ 1)" };
        var subE2 = new SubjectModule { Name = "Tin học", Semester = "Học kỳ 2 (Năm thứ 1)" };

        var scB = new SchoolClass
        {
            Name = "TC Chế biến món ăn B",
            ClassCode = "TCCBMAB29",
            CohortLabel = "Khóa 29"
        };
        var sB1 = new StudentProfile { StudentCode = "B01", FirstName = "Nguyễn", LastName = "An", BirthDate = "12/05/2009" };
        var subB1 = new SubjectModule { Name = "Pháp luật", Semester = "Học kỳ 1 (Năm thứ 1)" };

        var entries = new List<(SchoolClass, List<(SubjectModule, List<StudentProfile>)>)>
        {
            (scE, [(subE2, [sE1]), (subE1, [sE1])]),
            (scB, [(subB1, [sB1])])
        };

        var settings = new AppSettings { TrainingHeadName = "TS. Hoàng Bích Thủy" };
        var tempFile = Path.Combine(Path.GetTempPath(), $"sctccd_multiclass_retake_{Guid.NewGuid():N}.xlsx");
        try
        {
            BuiltInReportEngine.ExportMultiClassRetakeSingleSheetWorkbook(entries, tempFile, settings);
            using var wb = new XLWorkbook(tempFile);
            Assert.Single(wb.Worksheets);

            var ws = wb.Worksheet(1);
            Assert.True(ws.PageSetup.CenterHorizontally);
            Assert.Equal("DANH SÁCH HỌC SINH THI LẠI", ws.Cell("A1").GetString());
            Assert.Equal("TC Chế biến món ăn E - Khóa 29", ws.Cell("A3").GetString());
            Assert.Equal("I", ws.Cell("A5").GetString());
            Assert.Equal("Giáo dục thể chất (Kỳ 1)", ws.Cell("B5").GetString());
            Assert.Equal("II", ws.Cell("A7").GetString());
            Assert.Equal("Tin học (Kỳ 2)", ws.Cell("B7").GetString());

            Assert.Equal("TC Chế biến món ăn B - Khóa 29", ws.Cell("A9").GetString());
            Assert.Equal("I", ws.Cell("A11").GetString()); // Reset về I cho lớp mới
            Assert.Equal("Pháp luật (Kỳ 1)", ws.Cell("B11").GetString());

            Assert.Equal("KT. TRƯỞNG PHÒNG ĐÀO TẠO", ws.Cell("D13").GetString());
            Assert.Equal("PHÓ TRƯỞNG PHÒNG", ws.Cell("D14").GetString());
            Assert.Equal("Hoàng Bích Thủy", ws.Cell("D19").GetString());

            var doc = BuiltInReportEngine.BuildMultiClassRetakePrintableDocument(entries, settings);
            Assert.Equal("DANH SÁCH HỌC SINH THI LẠI", doc.ReportTitle);
            Assert.True(doc.Table.Rows.Count >= 6);
        }
        finally
        {
            if (File.Exists(tempFile)) File.Delete(tempFile);
        }
    }

    [Fact]
    public void ConductImport_ParsesMultiYearExcel_AndMapsToSemesterAcademicYear()
    {
        Assert.Equal("2025-2026", ConductAndDepartmentService.ResolveConductAcademicYearForSemester("2025 - 2027", 1));
        Assert.Equal("2025-2026", ConductAndDepartmentService.ResolveConductAcademicYearForSemester("2025 - 2027", 2));
        Assert.Equal("2026-2027", ConductAndDepartmentService.ResolveConductAcademicYearForSemester("2025 - 2027", 3));
        Assert.Equal("2026-2027", ConductAndDepartmentService.ResolveConductAcademicYearForSemester("2025 - 2027", 4));
        Assert.Equal("2024-2025", ConductAndDepartmentService.ResolveConductAcademicYearForSemester("2024 - 2026", 2));

        var tempFile = Path.Combine(Path.GetTempPath(), $"sctccd_conduct_{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("K28");
                ws.Range("A1:F1").Merge().Value = "SINH VIÊN";
                ws.Range("G1:H1").Merge().Value = "2024-2025";
                ws.Range("I1:J1").Merge().Value = "2025-2026";
                ws.Range("K1:L1").Merge().Value = "TỔNG KẾT";

                string[] subHeaders = ["STT", "Mã SV", "Họ đệm", "Tên", "Ngày sinh", "Giới tính", "Điểm", "Loại", "Điểm", "Loại", "TBC", "Xếp loại"];
                for (int c = 0; c < subHeaders.Length; c++)
                    ws.Cell(2, c + 1).Value = subHeaders[c];

                ws.Cell(3, 1).Value = 1;
                ws.Cell(3, 2).Value = "TC01K28A01";
                ws.Cell(3, 3).Value = "Phạm Ngô Hoàng";
                ws.Cell(3, 4).Value = "Anh";
                ws.Cell(3, 5).Value = "30/03/2009";
                ws.Cell(3, 6).Value = "Nam";
                ws.Cell(3, 7).Value = 74;
                ws.Cell(3, 8).Value = "Khá";
                ws.Cell(3, 9).Value = 82;
                ws.Cell(3, 10).Value = "Tốt";
                ws.Cell(3, 11).Value = 78;
                ws.Cell(3, 12).Value = "Khá";
                wb.SaveAs(tempFile);
            }

            var workspace = new CohortWorkspace();
            var cls = new SchoolClass { Name = "CBMA A K28", CohortLabel = "Khóa 28", AcademicYears = "2024 - 2026" };
            cls.Students.Add(new StudentProfile { StudentCode = "TC01K28A01", FirstName = "Phạm Ngô Hoàng", LastName = "Anh" });
            workspace.Classes.Add(cls);

            var res = ConductAndDepartmentService.ImportConductExcel(workspace, tempFile);
            Assert.Equal(2, res.ImportedCount);
            Assert.Equal(["2024-2025", "2025-2026"], res.YearsDetected.ToArray());
            Assert.Equal(1, res.MatchedClassesCount);

            var y1 = workspace.ConductRecords.First(r => r.AcademicYear == "2024-2025");
            Assert.Equal(cls.Id, y1.ClassId);
            Assert.Equal(74, y1.Score);
            Assert.Equal("Khá", y1.Classification);

            var y2 = workspace.ConductRecords.First(r => r.AcademicYear == "2025-2026");
            Assert.Equal(82, y2.Score);
            Assert.Equal("Tốt", y2.Classification);
        }
        finally
        {
            if (File.Exists(tempFile)) File.Delete(tempFile);
        }
    }

    [Fact]
    public void AcademicConductReport_ExportsPerDepartmentSheetsAndSummarySheet_WithAutoLatestSemester()
    {
        var workspace = new CohortWorkspace();

        var clsDL = new SchoolClass { Name = "CBMA A", CohortLabel = "Khóa 28", AcademicYears = "2024 - 2026" };
        var st1 = new StudentProfile { StudentCode = "DL01", FirstName = "Nguyễn", LastName = "An" };
        var st2 = new StudentProfile { StudentCode = "DL02", FirstName = "Trần", LastName = "Bình" };
        clsDL.Students.AddRange([st1, st2]);

        var subK1 = new SubjectModule { Name = "Tin học", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 2 };
        var subK2 = new SubjectModule { Name = "Pháp luật", Semester = "Học kỳ 2 (Năm thứ 1)", Credits = 2 };
        subK1.Grades.Add(new StudentSubjectGrade { StudentCode = "DL01", Summary1 = 8.5 });
        subK2.Grades.Add(new StudentSubjectGrade { StudentCode = "DL01", Summary1 = 8.2 });
        subK2.Grades.Add(new StudentSubjectGrade { StudentCode = "DL02", Summary1 = 7.2 });
        clsDL.Subjects.AddRange([subK1, subK2]); // Kỳ 3 trống -> phải tự chọn Kỳ 2 -> năm RL 2024-2025!

        var clsDien = new SchoolClass { Name = "Điện CN&DD A", CohortLabel = "Khóa 29", AcademicYears = "2025 - 2027" };
        var st3 = new StudentProfile { StudentCode = "DI01", FirstName = "Lê", LastName = "Cường" };
        clsDien.Students.Add(st3);
        var subDienK1 = new SubjectModule { Name = "An toàn điện", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 2 };
        subDienK1.Grades.Add(new StudentSubjectGrade { StudentCode = "DI01", Summary1 = 6.5 });
        clsDien.Subjects.Add(subDienK1);

        workspace.Classes.AddRange([clsDL, clsDien]);
        workspace.Departments.Add(new DepartmentGroup { Name = "KHOA DU LỊCH", ShortName = "K. DL", ClassIds = [clsDL.Id] });
        workspace.Departments.Add(new DepartmentGroup { Name = "KHOA ĐIỆN", ShortName = "K. Điện", ClassIds = [clsDien.Id] });

        workspace.ConductRecords.Add(new ConductRecord { StudentCode = "DL01", AcademicYear = "2024-2025", Score = 84, Classification = "Tốt" });
        workspace.ConductRecords.Add(new ConductRecord { StudentCode = "DL02", AcademicYear = "2024-2025", Score = 75, Classification = "Khá" });
        workspace.ConductRecords.Add(new ConductRecord { StudentCode = "DI01", AcademicYear = "2025-2026", Score = 92, Classification = "Xuất sắc" });

        // Đảm bảo điểm RL năm khác không bị lẫn
        workspace.ConductRecords.Add(new ConductRecord { StudentCode = "DL01", AcademicYear = "2025-2026", Score = 55, Classification = "Trung bình" });

        Assert.Equal(2, ConductAndDepartmentService.ResolveLatestNonEmptySemester(clsDL));
        Assert.Equal(1, ConductAndDepartmentService.ResolveLatestNonEmptySemester(clsDien));

        var tempFile = Path.Combine(Path.GetTempPath(), $"sctccd_kqht_rl_{Guid.NewGuid():N}.xlsx");
        try
        {
            AcademicConductReportService.ExportAcademicConductSummaryWorkbook(
                workspace.Classes,
                workspace,
                tempFile,
                forcedSemesterNumber: null);

            using var wb = new XLWorkbook(tempFile);
            Assert.Equal(["K. DL", "K. Điện", "TONG HOP"], wb.Worksheets.Select(w => w.Name).ToArray());

            var wsDl = wb.Worksheet("K. DL");
            Assert.True(wsDl.PageSetup.CenterHorizontally);
            Assert.Equal("TỔNG HỢP KẾT QUẢ HỌC TẬP - RÈN LUYỆN", wsDl.Cell("A1").GetString());
            Assert.Equal("KHOA DU LỊCH", wsDl.Cell("A2").GetString());
            Assert.Equal(2, wsDl.Cell("D6").GetValue<int>()); // SLHS = 2
            Assert.Equal(1, wsDl.Cell("F7").GetValue<int>()); // Học tập Giỏi = 1 (8.2)
            Assert.Equal(1, wsDl.Cell("F8").GetValue<int>()); // Học tập Khá = 1 (7.2)
            Assert.Equal(1, wsDl.Cell("I7").GetValue<int>()); // Rèn luyện Tốt = 1 (năm 2024-2025, không lấy 2025-2026!)
            Assert.Equal(1, wsDl.Cell("I8").GetValue<int>()); // Rèn luyện Khá = 1
            Assert.Equal("Cộng", wsDl.Cell("A11").GetString());
            Assert.Equal("Cộng toàn khoa", wsDl.Cell("A12").GetString());

            var wsSum = wb.Worksheet("TONG HOP");
            Assert.True(wsSum.PageSetup.CenterHorizontally);
            Assert.Equal(2, wsSum.Cell("E6").GetValue<int>()); // Tổng 2 lớp TC

            var script = SqlServerStorageService.GetInitScriptContent();
            Assert.Contains("dbo.ConductRecords", script);
            Assert.Contains("dbo.DepartmentGroups", script);

            // Kiểm tra chọn học kỳ riêng cho từng lớp (Lớp DL chọn Kỳ 1, Lớp Điện chọn Kỳ 1)
            var overrides = new Dictionary<string, int>
            {
                [clsDL.Id] = 1,
                [clsDien.Id] = 1
            };
            var overrideStats = AcademicConductReportService.BuildStatsForClasses(workspace.Classes, workspace, null, overrides);
            Assert.Equal(1, overrideStats.First(s => s.SchoolClass.Id == clsDL.Id).SelectedSemesterNumber);
            Assert.Equal(1, overrideStats.First(s => s.SchoolClass.Id == clsDien.Id).SelectedSemesterNumber);
        }
        finally
        {
            if (File.Exists(tempFile)) File.Delete(tempFile);
        }
    }

    [Fact]
    public void ConductImportPreview_ParsesWordDocxAndExcelEvaluationForms_AndMatchesStudentsByNameAndDob()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), $"sctccd_conduct_word_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);
        try
        {
            // 1. Tạo file Excel mẫu Ảnh 2
            var xlsxPath = Path.Combine(tempDir, "eval.xlsx");
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("Sheet1");
                ws.Range("A3:I3").Merge().Value = "BẢNG ĐÁNH GIÁ XẾP LOẠI RÈN LUYỆN NĂM HỌC 2025 - 2026";
                ws.Range("A5:I5").Merge().Value = "Lớp: TC KTDN K29C   Khoa: Kinh tế";

                ws.Range("A6:A7").Merge().Value = "TT";
                ws.Range("B6:C7").Merge().Value = "Họ và tên";
                ws.Range("D6:D7").Merge().Value = "Ngày, tháng, năm sinh";
                ws.Range("E6:F6").Merge().Value = "KQ rèn luyện HK 1";
                ws.Range("G6:H6").Merge().Value = "KQ rèn luyện HK 2";
                ws.Range("I6:J6").Merge().Value = "Kết quả rèn luyện năm học";
                ws.Cell("E7").Value = "Tổng số điểm";
                ws.Cell("F7").Value = "Xếp loại";
                ws.Cell("G7").Value = "Tổng số điểm";
                ws.Cell("H7").Value = "Xếp loại";
                ws.Cell("I7").Value = "Tổng số điểm";
                ws.Cell("J7").Value = "Xếp loại";

                ws.Cell("A8").Value = 1;
                ws.Cell("B8").Value = "Hồ Thị Uyên";
                ws.Cell("C8").Value = "Chi";
                ws.Cell("D8").Value = "03/01/2009";
                ws.Cell("E8").Value = 81;
                ws.Cell("F8").Value = "Tốt";
                ws.Cell("G8").Value = 81;
                ws.Cell("H8").Value = "Tốt";
                ws.Cell("I8").Value = 81;
                ws.Cell("J8").Value = "Khá";
                wb.SaveAs(xlsxPath);
            }

            // 2. Tạo file Word .docx mẫu Ảnh 1 bằng ZipArchive thuần OOXML
            var docxPath = Path.Combine(tempDir, "eval.docx");
            const string docXml = """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p><w:r><w:t>BẢNG ĐÁNH GIÁ XẾP LOẠI RÈN LUYỆN HỌC KỲ</w:t></w:r></w:p>
                    <w:p><w:r><w:t>Học kỳ: IV.  Năm học: 2025 - 2026</w:t></w:r></w:p>
                    <w:p><w:r><w:t>Lớp: Điện K28B   Khoa: Điện-Điện tử.   Khóa học: 2024</w:t></w:r></w:p>
                    <w:tbl>
                      <w:tr>
                        <w:tc><w:p><w:r><w:t>TT</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Họ và tên</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Ngày, tháng, năm sinh</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Học sinh tự đánh giá</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>GVCN đánh giá</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Khoa đánh giá</w:t></w:r></w:p></w:tc>
                      </w:tr>
                      <w:tr>
                        <w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Tổng số điểm</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Xếp loại</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Tổng số điểm</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Xếp loại</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Tổng số điểm</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Xếp loại</w:t></w:r></w:p></w:tc>
                      </w:tr>
                      <w:tr>
                        <w:tc><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Trịnh Hoàng Cường</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>24/09/2009</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>70</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Khá</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>75</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Khá</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>78</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Khá</w:t></w:r></w:p></w:tc>
                      </w:tr>
                    </w:tbl>
                  </w:body>
                </w:document>
                """;
            using (var zip = System.IO.Compression.ZipFile.Open(docxPath, System.IO.Compression.ZipArchiveMode.Create))
            {
                var entry = zip.CreateEntry("word/document.xml");
                using var sw = new StreamWriter(entry.Open(), Encoding.UTF8);
                sw.Write(docXml);
            }

            var workspace = new CohortWorkspace();
            var clsKtdn = new SchoolClass { Name = "TC KTDN K29C", ClassCode = "TCKTDNC29" };
            clsKtdn.Students.Add(new StudentProfile { StudentCode = "KTDN01", FirstName = "Hồ Thị Uyên", LastName = "Chi", BirthDate = "03/01/2009" });

            var clsDien = new SchoolClass { Name = "Điện K28B", ClassCode = "TCDK28B" };
            clsDien.Students.Add(new StudentProfile { StudentCode = "DIEN01", FirstName = "Trịnh Hoàng", LastName = "Cường", BirthDate = "24/09/2009" });
            workspace.Classes.AddRange([clsKtdn, clsDien]);

            var preview = ConductAndDepartmentService.ParseConductFilesForPreview(workspace, [xlsxPath, docxPath]);
            Assert.Equal(2, preview.Count);

            var rExcel = preview.First(r => r.SourceFile == "eval.xlsx");
            Assert.Equal("KTDN01", rExcel.StudentCode);
            Assert.Equal("2025-2026", rExcel.AcademicYear);
            Assert.Equal(81, rExcel.Score);
            Assert.Equal("Khá", rExcel.Classification); // Ưu tiên Kết quả năm học

            var rWord = preview.First(r => r.SourceFile == "eval.docx");
            Assert.Equal("DIEN01", rWord.StudentCode);
            Assert.Equal("2025-2026", rWord.AcademicYear);
            Assert.Equal(78, rWord.Score); // Ưu tiên Khoa đánh giá
            Assert.Equal("Khá", rWord.Classification);

            var res = ConductAndDepartmentService.CommitConductPreviewRows(workspace, preview);
            Assert.Equal(2, res.ImportedCount);
            Assert.Contains("2025-2026", workspace.ConductAcademicYears);
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public void TeacherHomeroomAssignment_SyncsWithSchoolClass_AndSqlSchemaHasTeachersTable()
    {
        var workspace = new CohortWorkspace();
        var cls1 = new SchoolClass { Name = "Điện A K28", ClassCode = "DA28" };
        var cls2 = new SchoolClass { Name = "Điện B K28", ClassCode = "DB28" };
        workspace.Classes.AddRange([cls1, cls2]);

        var t1 = new TeacherProfile { FullName = "Nguyễn Văn A", Phone = "0912345678" };
        var t2 = new TeacherProfile { FullName = "Trần Thị B", Phone = "0987654321" };
        workspace.Teachers.AddRange([t1, t2]);

        ConductAndDepartmentService.AssignHomeroomClassesToTeacher(workspace, t1.Id, [cls1.Id, cls2.Id]);
        Assert.Equal(2, t1.HomeroomClassIds.Count);
        Assert.Equal("Nguyễn Văn A", cls1.HomeroomTeacher);
        Assert.Equal("Nguyễn Văn A", cls2.HomeroomTeacher);
        Assert.True(cls1.IsDirtyForSql);

        // Chuyển cls2 sang GV B -> tự gỡ khỏi GV A
        ConductAndDepartmentService.AssignHomeroomClassesToTeacher(workspace, t2.Id, [cls2.Id]);
        Assert.Single(t1.HomeroomClassIds);
        Assert.Single(t2.HomeroomClassIds);
        Assert.Equal("Trần Thị B", cls2.HomeroomTeacher);
        Assert.Equal(t2.Id, ConductAndDepartmentService.FindHomeroomTeacherForClass(workspace.Teachers, cls2)?.Id);

        var script = SqlServerStorageService.GetInitScriptContent();
        Assert.Contains("dbo.Teachers", script);
        Assert.Contains("dbo.ConductAcademicYears", script);
    }

    [Fact]
    public void ConductImportPreview_ListsExcelSheets_AndRespectsSelectedSheetsFilter()
    {
        var tempFile = Path.Combine(Path.GetTempPath(), $"sctccd_conduct_sheets_{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var wb = new XLWorkbook())
            {
                var ws1 = wb.Worksheets.Add("Kỳ 1");
                ws1.Cell(1, 1).Value = "SINH VIÊN";
                ws1.Cell(1, 7).Value = "2024-2025";
                ws1.Cell(2, 1).Value = "STT";
                ws1.Cell(2, 2).Value = "Mã SV";
                ws1.Cell(2, 3).Value = "Họ đệm";
                ws1.Cell(2, 4).Value = "Tên";
                ws1.Cell(2, 5).Value = "Ngày sinh";
                ws1.Cell(2, 6).Value = "Giới tính";
                ws1.Cell(2, 7).Value = "Điểm";
                ws1.Cell(2, 8).Value = "Loại";
                ws1.Cell(3, 1).Value = 1;
                ws1.Cell(3, 2).Value = "SV001";
                ws1.Cell(3, 3).Value = "Nguyễn Văn";
                ws1.Cell(3, 4).Value = "Một";
                ws1.Cell(3, 5).Value = "01/01/2008";
                ws1.Cell(3, 6).Value = "Nam";
                ws1.Cell(3, 7).Value = 75;
                ws1.Cell(3, 8).Value = "Khá";

                var ws2 = wb.Worksheets.Add("Kỳ 2");
                ws2.Cell(1, 1).Value = "SINH VIÊN";
                ws2.Cell(1, 7).Value = "2025-2026";
                ws2.Cell(2, 1).Value = "STT";
                ws2.Cell(2, 2).Value = "Mã SV";
                ws2.Cell(2, 3).Value = "Họ đệm";
                ws2.Cell(2, 4).Value = "Tên";
                ws2.Cell(2, 5).Value = "Ngày sinh";
                ws2.Cell(2, 6).Value = "Giới tính";
                ws2.Cell(2, 7).Value = "Điểm";
                ws2.Cell(2, 8).Value = "Loại";
                ws2.Cell(3, 1).Value = 1;
                ws2.Cell(3, 2).Value = "SV002";
                ws2.Cell(3, 3).Value = "Trần Thị";
                ws2.Cell(3, 4).Value = "Hai";
                ws2.Cell(3, 5).Value = "02/02/2008";
                ws2.Cell(3, 6).Value = "Nữ";
                ws2.Cell(3, 7).Value = 88;
                ws2.Cell(3, 8).Value = "Tốt";

                wb.SaveAs(tempFile);
            }

            var sheets = ConductAndDepartmentService.GetExcelSheetsForFiles([tempFile]);
            Assert.Equal(2, sheets.Count);
            Assert.Equal("Kỳ 1", sheets[0].SheetName);
            Assert.Equal("Kỳ 2", sheets[1].SheetName);
            Assert.True(sheets[0].UsedRowCount > 0);
            Assert.True(sheets[1].UsedRowCount > 0);

            var workspace = new CohortWorkspace();
            var filter = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase)
            {
                [tempFile] = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "kỳ 2" }
            };

            var rows = ConductAndDepartmentService.ParseConductFilesForPreview(workspace, [tempFile], filter);
            Assert.Single(rows);
            Assert.Equal("SV002", rows[0].StudentCode);
            Assert.Equal("Kỳ 2", rows[0].SourceSheet);
            Assert.Equal(88, rows[0].Score);
        }
        finally
        {
            if (File.Exists(tempFile)) File.Delete(tempFile);
        }
    }

    [Fact]
    public void AutoEstimateConductScores_Assigns71BelowSevenAnd73AtOrAboveSeven_AndRespectsOverwriteFlag()
    {
        var workspace = new CohortWorkspace();
        var cls = new SchoolClass
        {
            Name = "TC Điện K28",
            AcademicYears = "2024 - 2026"
        };
        cls.Students.Add(new StudentProfile { StudentCode = "SV1", FirstName = "Nguyễn", LastName = "Một" });
        cls.Students.Add(new StudentProfile { StudentCode = "SV2", FirstName = "Trần", LastName = "Hai" });
        cls.Students.Add(new StudentProfile { StudentCode = "SV3", FirstName = "Lê", LastName = "Ba" });
        cls.Students.Add(new StudentProfile { StudentCode = "SV4", FirstName = "Phạm", LastName = "Bốn" });

        var subject = new SubjectModule
        {
            Name = "An toàn điện",
            Semester = "Học kỳ 1 (Năm thứ 1)",
            Credits = 3
        };
        subject.Grades.Add(new StudentSubjectGrade { StudentCode = "SV1", Summary1 = 6.5 });
        subject.Grades.Add(new StudentSubjectGrade { StudentCode = "SV2", Summary1 = 7.8 });
        subject.Grades.Add(new StudentSubjectGrade { StudentCode = "SV3", Summary1 = 7.0 });
        cls.Subjects.Add(subject);
        workspace.Classes.Add(cls);

        var res1 = ConductAndDepartmentService.AutoEstimateConductScoresForClass(
            workspace, cls, "2024-2025", 1, overwriteExisting: true);
        Assert.Equal(3, res1.CreatedCount);
        Assert.Equal(0, res1.UpdatedCount);
        Assert.Equal(1, res1.SkippedNoGpaCount);

        var sv1 = workspace.ConductRecords.Single(r => r.StudentCode == "SV1");
        var sv2 = workspace.ConductRecords.Single(r => r.StudentCode == "SV2");
        var sv3 = workspace.ConductRecords.Single(r => r.StudentCode == "SV3");
        Assert.Equal(71, sv1.Score);
        Assert.Equal("Khá", sv1.Classification);
        Assert.Equal(73, sv2.Score);
        Assert.Equal("Khá", sv2.Classification);
        Assert.Equal(73, sv3.Score);
        Assert.Equal("Khá", sv3.Classification);

        // Giữ nguyên khi overwriteExisting = false
        sv1.Score = 85;
        var res2 = ConductAndDepartmentService.AutoEstimateConductScoresForClass(
            workspace, cls, "2024-2025", 1, overwriteExisting: false);
        Assert.Equal(3, res2.SkippedExistingCount);
        Assert.Equal(85, sv1.Score);

        // Ghi đè khi overwriteExisting = true
        var res3 = ConductAndDepartmentService.AutoEstimateConductScoresForClass(
            workspace, cls, "2024-2025", 1, overwriteExisting: true);
        Assert.Equal(3, res3.UpdatedCount);
        Assert.Equal(71, sv1.Score);
    }

    [Fact]
    public void SwapOrMoveConductAcademicYear_MovesWhenTargetEmpty_AndSwapsWhenBothHaveScores()
    {
        var workspace = new CohortWorkspace();
        var cls = new SchoolClass { Name = "TC Điện K28", AcademicYears = "2024 - 2026" };
        cls.Students.Add(new StudentProfile { StudentCode = "SV01", FirstName = "Nguyễn", LastName = "An" });
        workspace.Classes.Add(cls);

        workspace.ConductRecords.Add(new ConductRecord
        {
            StudentCode = "SV01",
            ClassId = cls.Id,
            ClassName = cls.Name,
            AcademicYear = "2025-2026",
            Score = 82,
            Classification = "Tốt"
        });
        workspace.ConductRecords.Add(new ConductRecord
        {
            StudentCode = "SV01",
            ClassId = cls.Id,
            ClassName = cls.Name,
            AcademicYear = "2026-2027"
        });

        // Move 2025-2026 -> 2026-2027 (vì 2026-2027 trống)
        var moveRes = ConductAndDepartmentService.SwapOrMoveConductAcademicYear(workspace, cls, "2025-2026", "2026-2027");
        Assert.False(moveRes.WasSwapped);
        Assert.Equal(1, moveRes.AffectedCount);
        var moved = Assert.Single(workspace.ConductRecords);
        Assert.Equal("2026-2027", moved.AcademicYear);
        Assert.Equal(82, moved.Score);

        // Thêm điểm khác ở 2025-2026 rồi hoán đổi
        workspace.ConductRecords.Add(new ConductRecord
        {
            StudentCode = "SV01",
            ClassId = cls.Id,
            ClassName = cls.Name,
            AcademicYear = "2025-2026",
            Score = 71,
            Classification = "Khá"
        });

        var swapRes = ConductAndDepartmentService.SwapOrMoveConductAcademicYear(workspace, cls, "2025-2026", "2026-2027");
        Assert.True(swapRes.WasSwapped);
        Assert.Equal(2, swapRes.AffectedCount);
        Assert.Equal(82, workspace.ConductRecords.Single(r => r.AcademicYear == "2025-2026").Score);
        Assert.Equal(71, workspace.ConductRecords.Single(r => r.AcademicYear == "2026-2027").Score);
    }

    [Fact]
    public void ConductImportPreview_SmartKeywordParser_PrioritizesAnnualTotalAndMatchesByNameAndDob()
    {
        var tempFile = Path.Combine(Path.GetTempPath(), $"sctccd_smart_conduct_{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("RL");
                ws.Cell(1, 1).Value = "DANH SÁCH RÈN LUYỆN NĂM HỌC 2025 - 2026";
                ws.Cell(3, 1).Value = "Họ tên";
                ws.Cell(3, 2).Value = "Ngày sinh";
                ws.Cell(3, 3).Value = "Điểm HK1";
                ws.Cell(3, 4).Value = "Điểm Tổng kết năm";
                ws.Cell(3, 5).Value = "Xếp loại";

                // Không có cột STT, không có dấu tiếng Việt, ngày sinh dạng đảo mm/dd/yyyy
                ws.Cell(4, 1).Value = "Nguyen Van Binh";
                ws.Cell(4, 2).Value = "10/15/2008";
                ws.Cell(4, 3).Value = 70;
                ws.Cell(4, 4).Value = 84;
                ws.Cell(4, 5).Value = "Tốt";
                ws.Cell(5, 1).Value = "Tổng cộng";

                wb.SaveAs(tempFile);
            }

            var workspace = new CohortWorkspace();
            var cls = new SchoolClass { Name = "TC Tin hoc A K28", AcademicYears = "2024 - 2026" };
            cls.Students.Add(new StudentProfile
            {
                StudentCode = "SV_BINH_01",
                FirstName = "Nguyễn Văn",
                LastName = "Bình",
                BirthDate = "15/10/2008",
                Gender = "Nam"
            });
            workspace.Classes.Add(cls);

            var rows = ConductAndDepartmentService.ParseConductFilesForPreview(workspace, [tempFile], null, cls);
            var row = Assert.Single(rows);
            Assert.Equal("SV_BINH_01", row.StudentCode);
            Assert.Equal(cls.Id, row.ClassId);
            Assert.Equal(84, row.Score);
            Assert.Equal("Tốt", row.Classification);
            Assert.StartsWith("✅", row.MatchStatus);
        }
        finally
        {
            if (File.Exists(tempFile)) File.Delete(tempFile);
        }
    }

    [Fact]
    public void ConductImportPreview_ImportsRankOnlyConductColumn_ExcelAndMultiYear()
    {
        var tempEval = Path.Combine(Path.GetTempPath(), $"sctccd_rankonly_eval_{Guid.NewGuid():N}.xlsx");
        var tempMulti = Path.Combine(Path.GetTempPath(), $"sctccd_rankonly_multi_{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("Sheet1");
                ws.Cell(1, 1).Value = "DANH SÁCH XẾP LOẠI RÈN LUYỆN 2025-2026";
                ws.Cell(2, 1).Value = "Mã SV";
                ws.Cell(2, 2).Value = "Họ tên";
                ws.Cell(2, 3).Value = "Ngày sinh";
                ws.Cell(2, 4).Value = "Điểm TB học tập";
                ws.Cell(2, 5).Value = "Xếp loại HT";
                ws.Cell(2, 6).Value = "Loại rèn luyện";

                ws.Cell(3, 1).Value = "SV01";
                ws.Cell(3, 2).Value = "Nguyễn Văn A";
                ws.Cell(3, 3).Value = "01/05/2008";
                ws.Cell(3, 4).Value = 8.1;
                ws.Cell(3, 5).Value = "Giỏi";
                ws.Cell(3, 6).Value = "Tốt";

                ws.Cell(4, 1).Value = "SV02";
                ws.Cell(4, 2).Value = "Trần Thị B";
                ws.Cell(4, 3).Value = "12/08/2008";
                ws.Cell(4, 4).Value = 6.9;
                ws.Cell(4, 5).Value = "Khá";
                ws.Cell(4, 6).Value = "Khá";

                wb.SaveAs(tempEval);
            }

            var ws1 = new CohortWorkspace();
            var cls = new SchoolClass { Name = "TC Điện K28", AcademicYears = "2024 - 2026" };
            cls.Students.Add(new StudentProfile { StudentCode = "SV01", FirstName = "Nguyễn Văn", LastName = "A", BirthDate = "01/05/2008" });
            cls.Students.Add(new StudentProfile { StudentCode = "SV02", FirstName = "Trần Thị", LastName = "B", BirthDate = "12/08/2008" });
            ws1.Classes.Add(cls);

            var rows1 = ConductAndDepartmentService.ParseConductFilesForPreview(ws1, [tempEval], null, cls);
            Assert.Equal(2, rows1.Count);
            Assert.Null(rows1[0].Score);
            Assert.Equal("Tốt", rows1[0].Classification);
            Assert.Null(rows1[1].Score);
            Assert.Equal("Khá", rows1[1].Classification);

            var commitRes = ConductAndDepartmentService.CommitConductPreviewRows(ws1, rows1);
            Assert.Equal(2, commitRes.ImportedCount);
            Assert.Equal("Tốt", ws1.ConductRecords.Single(r => r.StudentCode == "SV01").Classification);
            Assert.Equal("Khá", ws1.ConductRecords.Single(r => r.StudentCode == "SV02").Classification);

            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("Multi");
                ws.Cell(1, 3).Value = "2025-2026";
                ws.Cell(2, 1).Value = "Mã SV";
                ws.Cell(2, 2).Value = "Họ và tên";
                ws.Cell(2, 3).Value = "Loại rèn luyện";
                ws.Cell(3, 1).Value = "SV01";
                ws.Cell(3, 2).Value = "Nguyễn Văn A";
                ws.Cell(3, 3).Value = "Xuất sắc";
                wb.SaveAs(tempMulti);
            }

            var ws2 = new CohortWorkspace();
            var rows2 = ConductAndDepartmentService.ParseConductFilesForPreview(ws2, [tempMulti]);
            var r2 = Assert.Single(rows2);
            Assert.Equal("2025-2026", r2.AcademicYear);
            Assert.Null(r2.Score);
            Assert.Equal("Xuất sắc", r2.Classification);
        }
        finally
        {
            if (File.Exists(tempEval)) File.Delete(tempEval);
            if (File.Exists(tempMulti)) File.Delete(tempMulti);
        }
    }

    [Fact]
    public void ExamPaperExport_RetakeOnlyMode_FiltersToRetakeStudentsOnly_InExcelAndPrintableDocs()
    {
        var tempFile = Path.Combine(Path.GetTempPath(), $"sctccd_exam_retake_{Guid.NewGuid():N}.xlsx");
        try
        {
            var sc = new SchoolClass { Name = "TC Điện K28", ClassCode = "TCD28", AcademicYears = "2024 - 2026" };
            sc.Students.Add(new StudentProfile { StudentCode = "SV1", FirstName = "Nguyễn", LastName = "Đạt", BirthDate = "01/01/2008" });
            sc.Students.Add(new StudentProfile { StudentCode = "SV2", FirstName = "Trần", LastName = "Trượt", BirthDate = "02/02/2008" });
            sc.Students.Add(new StudentProfile { StudentCode = "SV3", FirstName = "Lê", LastName = "Vắng", BirthDate = "03/03/2008" });
            sc.Students.Add(new StudentProfile { StudentCode = "SV4", FirstName = "Phạm", LastName = "Nghỉ", BirthDate = "04/04/2008", DropoutFromSemester = "Kỳ 1" });

            var sub = new SubjectModule
            {
                SubjectCode = "GDCT",
                Name = "Giáo dục chính trị",
                Semester = "Học kỳ 1 (Năm thứ 1)",
                Credits = 2
            };
            sub.Grades.Add(new StudentSubjectGrade { StudentCode = "SV1", TestAverage = 8.0, Exam1 = 8.0, Summary1 = 8.0 });
            sub.Grades.Add(new StudentSubjectGrade { StudentCode = "SV2", TestAverage = 4.0, Exam1 = 4.0, Summary1 = 4.0 });
            sub.Grades.Add(new StudentSubjectGrade { StudentCode = "SV3", TestAverage = 6.0 }); // vắng cả L1 & L2
            sub.Grades.Add(new StudentSubjectGrade { StudentCode = "SV4", TestAverage = 2.0, Exam1 = 2.0, Summary1 = 2.0 });
            sc.Subjects.Add(sub);

            var req = new ExamPaperSubjectRequest
            {
                SubjectCode = "GDCT",
                SubjectName = "Giáo dục chính trị",
                Semester = "Học kỳ 1 (Năm thứ 1)",
                Credits = 2,
                ExamType = ExamPaperType.Written,
                ExamDate = "Sáng 29/12/2026",
                ExamRoom = "Phòng 4.03",
                RetakeOnly = true
            };

            var retakeStudents = ExamPaperExportService.GetRetakeStudentsForSubject(sc, req);
            Assert.Equal(2, retakeStudents.Count);
            Assert.Contains(retakeStudents, s => s.StudentCode == "SV2");
            Assert.Contains(retakeStudents, s => s.StudentCode == "SV3");
            Assert.DoesNotContain(retakeStudents, s => s.StudentCode == "SV1");
            Assert.DoesNotContain(retakeStudents, s => s.StudentCode == "SV4");

            Assert.StartsWith("BienBanThiLai_", ExamPaperExportService.BuildDefaultFileName(sc, req));

            ExamPaperExportService.ExportSubjectExamPaperWorkbook(sc, req, new SCTCCD.Settings.AppSettings(), tempFile);
            using (var wb = new XLWorkbook(tempFile))
            {
                var ws = wb.Worksheet(ExamPaperExportService.SheetDsLyThuyet);
                Assert.Contains("(LẦN 2)", ws.Cell(3, 1).GetString());
                var exportedCodes = new List<string>();
                for (int r = 1; r <= ws.LastRowUsed()!.RowNumber(); r++)
                {
                    var code = ws.Cell(r, 3).GetString().Trim();
                    if (code.StartsWith("SV", StringComparison.OrdinalIgnoreCase))
                        exportedCodes.Add(code);
                }
                Assert.Equal(2, exportedCodes.Count);
                Assert.Contains("SV2", exportedCodes);
                Assert.Contains("SV3", exportedCodes);
            }

            var docs = ExamPaperExportService.BuildPrintableDocuments(sc, req, new SCTCCD.Settings.AppSettings());
            Assert.Equal(2, docs.Count);
            Assert.Contains("(LẦN 2)", docs[0].Document.ReportTitle);
            Assert.Equal(2, docs[0].Document.Table.Rows.Count);
            Assert.Equal(2, docs[1].Document.Table.Rows.Count);
        }
        finally
        {
            if (File.Exists(tempFile)) File.Delete(tempFile);
        }
    }

    [Fact]
    public void ExamPaperExport_MultiClassBatch_AndAllExcelExports_UseFitOneByOnePageSetup()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), $"sctccd_multiclass_exampaper_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);
        try
        {
            var ws = new CohortWorkspace();

            var cls1 = new SchoolClass { Name = "TC Điện A K28", ClassCode = "DA28", AcademicYears = "2024 - 2026" };
            cls1.Students.Add(new StudentProfile { StudentCode = "A1", FirstName = "Nguyễn", LastName = "Rớt" });
            var sub1 = new SubjectModule { SubjectCode = "GDCT", Name = "Giáo dục chính trị", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 2 };
            sub1.Grades.Add(new StudentSubjectGrade { StudentCode = "A1", TestAverage = 4.0, Exam1 = 4.0, Summary1 = 4.0 });
            cls1.Subjects.Add(sub1);

            var cls2 = new SchoolClass { Name = "TC Điện B K28", ClassCode = "DB28", AcademicYears = "2024 - 2026" };
            cls2.Students.Add(new StudentProfile { StudentCode = "B1", FirstName = "Trần", LastName = "Đạt" });
            var sub2 = new SubjectModule { SubjectCode = "GDCT", Name = "Giáo dục chính trị", Semester = "Học kỳ 1 (Năm thứ 1)", Credits = 2 };
            sub2.Grades.Add(new StudentSubjectGrade { StudentCode = "B1", TestAverage = 8.0, Exam1 = 8.0, Summary1 = 8.0 });
            cls2.Subjects.Add(sub2);

            var cls3 = new SchoolClass { Name = "TC Chưa Lịch K28", ClassCode = "CL28", AcademicYears = "2024 - 2026" };

            ws.Classes.AddRange([cls1, cls2, cls3]);
            ws.ExamPaperSchedules.Add(new ExamPaperScheduleItem
            {
                ClassId = cls1.Id,
                Semester = "Học kỳ 1 (Năm thứ 1)",
                SubjectCode = "GDCT",
                SubjectName = "Giáo dục chính trị",
                Credits = 2,
                ExamType = (int)ExamPaperType.Written,
                ExamSession = "Sáng",
                ExamDateIso = "2026-12-30",
                IsSelected = true,
                AddedOrder = 10
            });
            ws.ExamPaperSchedules.Add(new ExamPaperScheduleItem
            {
                ClassId = cls2.Id,
                Semester = "Học kỳ 1 (Năm thứ 1)",
                SubjectCode = "GDCT",
                SubjectName = "Giáo dục chính trị",
                Credits = 2,
                ExamType = (int)ExamPaperType.Written,
                ExamSession = "Chiều",
                ExamDateIso = "2026-12-30",
                IsSelected = true,
                AddedOrder = 20
            });

            var settings = new SCTCCD.Settings.AppSettings();

            // Normal mode: xuất 2 file (cls1 & cls2), bỏ qua cls3 chưa phân lịch
            var normalDir = Path.Combine(tempDir, "normal");
            var normalFiles = ExamPaperExportService.ExportMultiClassExamPaperWorkbooks(
                ws, [cls1, cls2, cls3], null, retakeOnly: false, settings, normalDir, createClassSubfolders: true);
            Assert.Equal(2, normalFiles.Count);

            using (var wb = new XLWorkbook(normalFiles[0]))
            {
                foreach (var sheet in wb.Worksheets)
                {
                    Assert.Equal(1, sheet.PageSetup.PagesWide);
                    Assert.Equal(1, sheet.PageSetup.PagesTall);
                    Assert.True(sheet.PageSetup.CenterHorizontally);
                }
            }

            // Retake mode: chỉ xuất 1 file cho cls1 (cls2 không có HV thi lại)
            var retakeDir = Path.Combine(tempDir, "retake");
            var retakeFiles = ExamPaperExportService.ExportMultiClassExamPaperWorkbooks(
                ws, [cls1, cls2, cls3], null, retakeOnly: true, settings, retakeDir, createClassSubfolders: false);
            var retakeFile = Assert.Single(retakeFiles);
            Assert.StartsWith("BienBanThiLai_", Path.GetFileName(retakeFile));

            // Kiểm tra xuất tổng hợp KQ Học tập & RL cũng Fit 1x1
            var acFile = Path.Combine(tempDir, "kq_ht_rl.xlsx");
            AcademicConductReportService.ExportAcademicConductSummaryWorkbook([cls1], ws, acFile, 1, settings);
            using (var wb = new XLWorkbook(acFile))
            {
                foreach (var sheet in wb.Worksheets)
                {
                    Assert.Equal(1, sheet.PageSetup.PagesWide);
                    Assert.Equal(1, sheet.PageSetup.PagesTall);
                    Assert.True(sheet.PageSetup.CenterHorizontally);
                }
            }
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public void ExamPaperExport_MultiClassMultiSemester_ExportsEachSemesterSeparately()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), $"sctccd_multisem_exampaper_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);
        try
        {
            var ws = new CohortWorkspace();
            var cls = new SchoolClass { Name = "TC Điện A K28", ClassCode = "DA28", AcademicYears = "2024 - 2026" };
            cls.Students.Add(new StudentProfile { StudentCode = "A1", FirstName = "Nguyễn", LastName = "An" });
            ws.Classes.Add(cls);

            ws.ExamPaperSchedules.Add(new ExamPaperScheduleItem
            {
                ClassId = cls.Id,
                Semester = "Học kỳ 1 (Năm thứ 1)",
                SubjectCode = "M1",
                SubjectName = "Môn Kỳ 1",
                Credits = 2,
                ExamType = (int)ExamPaperType.Written,
                ExamDateIso = "2026-12-20",
                IsSelected = true,
                AddedOrder = 10
            });
            ws.ExamPaperSchedules.Add(new ExamPaperScheduleItem
            {
                ClassId = cls.Id,
                Semester = "Học kỳ 2 (Năm thứ 1)",
                SubjectCode = "M2",
                SubjectName = "Môn Kỳ 2",
                Credits = 3,
                ExamType = (int)ExamPaperType.Written,
                ExamDateIso = "2026-12-25",
                IsSelected = true,
                AddedOrder = 20
            });

            var sems = ExamPaperExportService.GetScheduledSemesterNumbers(ws, cls.Id);
            Assert.Equal([1, 2], sems);

            var files = ExamPaperExportService.ExportMultiClassExamPaperWorkbooks(
                ws,
                [(cls, 1), (cls, 2)],
                retakeOnly: false,
                new SCTCCD.Settings.AppSettings(),
                tempDir,
                createClassSubfolders: true);

            Assert.Equal(2, files.Count);
            Assert.Contains(files, f => f.Contains("Ky_1"));
            Assert.Contains(files, f => f.Contains("Ky_2"));
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public void ExamPaperExport_AllowsBlankExamDateTime_AndFormatsDdMmYyyyWhenPresent()
    {
        var ws = new CohortWorkspace();
        var cls = new SchoolClass { Name = "TC Điện A K28", ClassCode = "DA28", AcademicYears = "2024 - 2026" };
        cls.Students.Add(new StudentProfile { StudentCode = "A1", FirstName = "Nguyễn", LastName = "An" });
        ws.Classes.Add(cls);

        ws.ExamPaperSchedules.Add(new ExamPaperScheduleItem
        {
            ClassId = cls.Id,
            Semester = "Học kỳ 1 (Năm thứ 1)",
            SubjectCode = "M1",
            SubjectName = "Môn để trống ngày",
            ExamType = (int)ExamPaperType.Written,
            ExamSession = string.Empty,
            ExamDateIso = string.Empty,
            IsSelected = true,
            AddedOrder = 20
        });
        ws.ExamPaperSchedules.Add(new ExamPaperScheduleItem
        {
            ClassId = cls.Id,
            Semester = "Học kỳ 1 (Năm thứ 1)",
            SubjectCode = "M2",
            SubjectName = "Môn có ngày",
            ExamType = (int)ExamPaperType.Practical,
            ExamSession = "Sáng",
            ExamDateIso = "2026-12-29",
            IsSelected = true,
            AddedOrder = 10
        });

        var reqs = ExamPaperExportService.BuildRequestsFromSavedSchedule(ws, cls, 1, retakeOnly: false);
        Assert.Equal(2, reqs.Count);
        Assert.Equal(string.Empty, reqs[0].ExamDate);
        Assert.Equal("Sáng 29/12/2026", reqs[1].ExamDate);
    }

    [Fact]
    public async Task SqlServerStorageService_BackupDatabase_ValidatesEmptyPath()
    {
        var svc = new SqlServerStorageService();
        var cfg = new SCTCCD.Settings.AppSettings
        {
            SqlServerInstance = @".\SQLEXPRESS",
            SqlDatabaseName = "SCTCCD_DB"
        };

        var res = await svc.BackupDatabaseAsync(cfg, "   ");
        Assert.False(res.Success);
        Assert.Contains(".bak", res.Message);
    }

    [Fact]
    public void ExamPaperSchedules_PersistAcrossAppRestart_AndPreserveNewestFirstOrder()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), $"sctccd_examsched_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);
        try
        {
            var settingsPath = Path.Combine(tempDir, "settings.json");
            var wsPath = Path.Combine(tempDir, "ws.json");

            var settingsSvc = new AppSettingsService(settingsPath);
            settingsSvc.Current.LastWorkspacePath = wsPath;
            settingsSvc.Save();

            var shell1 = new AppShellController(settingsSvc, new WorkspaceStorageService(wsPath));
            var cls = new SchoolClass { Name = "TC Điện K29", ClassCode = "TCD29" };
            shell1.Workspace.Classes.Add(cls);
            shell1.Workspace.ExamPaperSchedules.Add(new ExamPaperScheduleItem
            {
                ClassId = cls.Id,
                Semester = "Học kỳ 2 (Năm thứ 1)",
                SubjectName = "Pháp luật",
                Credits = 1,
                ExamType = (int)ExamPaperType.Written,
                ExamSession = "Sáng",
                ExamDateIso = "2026-12-24",
                ExamRoom = "Phòng 4.03",
                AddedOrder = 100
            });
            shell1.Workspace.ExamPaperSchedules.Add(new ExamPaperScheduleItem
            {
                ClassId = cls.Id,
                Semester = "Học kỳ 2 (Năm thứ 1)",
                SubjectName = "Tiếng Anh",
                Credits = 4,
                ExamType = (int)ExamPaperType.English,
                ExamSession = "Chiều",
                ExamDateIso = "2026-12-25",
                ExamRoom = "Phòng 2.01",
                AddedOrder = 200
            });
            shell1.SaveExamPaperSchedules();

            // Mở lại phiên mới: dữ liệu lịch thi vẫn nguyên vẹn và sort mới nhất lên đầu
            var reloadedSettings = new AppSettingsService(settingsPath);
            reloadedSettings.Load();
            var shell2 = new AppShellController(reloadedSettings, new WorkspaceStorageService(wsPath));
            var loaded = shell2.Workspace.ExamPaperSchedules
                .Where(x => x.ClassId == cls.Id)
                .OrderByDescending(x => x.AddedOrder)
                .ToList();

            Assert.Equal(2, loaded.Count);
            Assert.Equal("Tiếng Anh", loaded[0].SubjectName);
            Assert.Equal("Chiều", loaded[0].ExamSession);
            Assert.Equal("2026-12-25", loaded[0].ExamDateIso);
            Assert.Equal("Phòng 2.01", loaded[0].ExamRoom);
            Assert.Equal("Pháp luật", loaded[1].SubjectName);
            Assert.Equal("Sáng", loaded[1].ExamSession);
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public void AppSettings_PersistsLastAcademicConductExportPreferences()
    {
        var tempPath = Path.Combine(Path.GetTempPath(), $"sctccd_ac_prefs_{Guid.NewGuid():N}.json");
        try
        {
            var settingsSvc = new AppSettingsService(tempPath);
            settingsSvc.Current.LastAcademicConductExport = new AcademicConductExportPreferences
            {
                HasSavedState = true,
                SemesterTag = "3",
                CohortFilter = "Khóa 28",
                DepartmentFilter = "dep-dien",
                SelectedClassIds = ["cls-a", "cls-b"],
                PerClassSemesters = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
                {
                    ["cls-a"] = 2,
                    ["cls-b"] = 3
                }
            };
            settingsSvc.Save();

            var reloadedSvc = new AppSettingsService(tempPath);
            reloadedSvc.Load();
            var loaded = reloadedSvc.Current.LastAcademicConductExport;

            Assert.NotNull(loaded);
            Assert.True(loaded.HasSavedState);
            Assert.Equal("3", loaded.SemesterTag);
            Assert.Equal("Khóa 28", loaded.CohortFilter);
            Assert.Equal("dep-dien", loaded.DepartmentFilter);
            Assert.Equal(["cls-a", "cls-b"], loaded.SelectedClassIds);
            Assert.Equal(2, loaded.PerClassSemesters["cls-a"]);
            Assert.Equal(3, loaded.PerClassSemesters["cls-b"]);
        }
        finally
        {
            if (File.Exists(tempPath)) File.Delete(tempPath);
        }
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
