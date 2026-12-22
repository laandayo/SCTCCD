using SCTCCD.Models;

namespace SCTCCD.Services;

public sealed class SemesterStudentSummary
{
    public int Index { get; init; }
    public StudentProfile Student { get; init; } = new();
    public Dictionary<string, StudentSubjectGrade> SubjectGrades { get; init; } = new();
    public double? SemesterGpa { get; init; }
    public string AcademicRank { get; init; } = string.Empty; // XS, Giỏi, Khá, TB, Yếu
    public string ConductRank { get; init; } = string.Empty;
    public double RetakeCredits { get; init; }
    public List<string> RetakeSubjectNames { get; init; } = [];
    public string Note { get; init; } = string.Empty;
    public bool IsFlaggedDroppedInSemester { get; init; }
}

public sealed class ClassificationStatRow
{
    public string RankCode { get; init; } = string.Empty; // XS, Giỏi, Khá, TB, Yếu
    public int Count { get; init; }
    public double Percentage { get; init; }
}

public sealed class RetakeCandidate
{
    public StudentProfile Student { get; init; } = new();
    public SubjectModule Subject { get; init; } = new();
    public StudentSubjectGrade Grade { get; init; } = new();
    public bool IsLowTestAverage { get; init; }
    public string Reason { get; init; } = string.Empty;
    public bool IsIncluded { get; set; } = true;
    public string Key => GradeCalculator.BuildRetakeCandidateKey(Subject.Id, Student.StudentCode);
}

public sealed class RetakeSubjectGroup
{
    public string RomanIndex { get; init; } = "I";
    public SubjectModule Subject { get; init; } = new();
    public List<(StudentProfile Student, StudentSubjectGrade Grade)> Students { get; init; } = [];
}

public sealed class SemesterSynthesisReport
{
    public string SemesterTitle { get; init; } = string.Empty;
    public List<SubjectModule> Subjects { get; init; } = [];
    public double TotalCredits => Subjects.Where(s => !s.ExcludeFromSummary).Sum(s => s.Credits);
    public List<SemesterStudentSummary> Rows { get; init; } = [];
    public List<ClassificationStatRow> ClassificationStats { get; init; } = [];
    public int EvaluatedStudentCount { get; init; }
    public List<RetakeSubjectGroup> RetakeGroups { get; init; } = [];
}

public static class GradeCalculator
{
    public static double? CalculateTestAverage(StudentSubjectGrade grade)
    {
        var reg = grade.GetRegularMarks().ToList();
        var per = grade.GetPeriodicMarks().ToList();
        var totalWeight = reg.Count * 1 + per.Count * 2;
        if (totalWeight == 0)
            return grade.TestAverage;

        var weightedSum = reg.Sum() * 1.0 + per.Sum() * 2.0;
        return Math.Round(weightedSum / totalWeight, 1, MidpointRounding.AwayFromZero);
    }

    public static void RecalculateGrade(
        StudentSubjectGrade grade,
        SubjectModule subject,
        StudentProfile? student = null)
    {
        if (student is not null && student.IsWithdrawnOrDropped && !grade.HasComponentMarks && !grade.Exam1.HasValue)
        {
            return;
        }

        if (grade.HasComponentMarks)
        {
            grade.TestAverage = CalculateTestAverage(grade);
        }

        if (subject.ExamMode == SubjectExamMode.WrittenAndOral)
        {
            if (grade.WrittenScore.HasValue && grade.OralScore.HasValue)
            {
                grade.Exam1 = Math.Round((grade.WrittenScore.Value + grade.OralScore.Value) / 2.0, 1, MidpointRounding.AwayFromZero);
            }
            else if (grade.WrittenScore.HasValue && !grade.Exam1.HasValue)
            {
                grade.Exam1 = grade.WrittenScore;
            }
        }
        else if (subject.ExamMode == SubjectExamMode.Internship)
        {
            if (grade.SupervisorScore.HasValue && grade.EnterpriseScore.HasValue)
            {
                grade.Summary1 = Math.Round((grade.SupervisorScore.Value + grade.EnterpriseScore.Value) / 2.0, 1, MidpointRounding.AwayFromZero);
                return;
            }
            if (grade.SupervisorScore.HasValue && !grade.EnterpriseScore.HasValue)
            {
                grade.Summary1 = Math.Round(grade.SupervisorScore.Value, 1, MidpointRounding.AwayFromZero);
                return;
            }
        }

        var wTest = subject.TestWeight > 0 ? subject.TestWeight : 0.4;
        var wExam = subject.ExamWeight > 0 ? subject.ExamWeight : 0.6;

        if (grade.TestAverage.HasValue && grade.Exam1.HasValue)
        {
            grade.Summary1 = Math.Round(
                wTest * grade.TestAverage.Value + wExam * grade.Exam1.Value,
                1,
                MidpointRounding.AwayFromZero);
        }
        else if (!grade.TestAverage.HasValue && grade.Exam1.HasValue && Math.Abs(grade.Exam1.Value) < 0.0001)
        {
            grade.Summary1 = 0;
        }

        if (grade.TestAverage.HasValue && grade.Exam2.HasValue)
        {
            grade.Summary2 = Math.Round(
                wTest * grade.TestAverage.Value + wExam * grade.Exam2.Value,
                1,
                MidpointRounding.AwayFromZero);
        }

        if (grade.TestAverage.HasValue && grade.Exam3.HasValue)
        {
            grade.Summary3 = Math.Round(
                wTest * grade.TestAverage.Value + wExam * grade.Exam3.Value,
                1,
                MidpointRounding.AwayFromZero);
        }
    }

    public static bool IsEligibleForExam(
        StudentSubjectGrade grade,
        StudentProfile? student = null,
        double minTestAverage = 5.0,
        double maxAbsencePercent = 20.0)
    {
        if (!string.IsNullOrWhiteSpace(grade.EligibilityOverride))
        {
            return !grade.EligibilityOverride.Contains("Không", StringComparison.OrdinalIgnoreCase);
        }

        if (student is not null && student.IsWithdrawnOrDropped)
            return false;

        if (grade.AbsencePercent > maxAbsencePercent)
            return false;

        if (!grade.TestAverage.HasValue)
            return false;

        return grade.TestAverage.Value >= minTestAverage;
    }

    public static string GetEligibilityLabel(
        StudentSubjectGrade grade,
        StudentProfile? student = null,
        double minTestAverage = 5.0,
        double maxAbsencePercent = 20.0)
    {
        if (!string.IsNullOrWhiteSpace(grade.EligibilityOverride))
            return grade.EligibilityOverride;

        return IsEligibleForExam(grade, student, minTestAverage, maxAbsencePercent)
            ? "Đủ điều kiện"
            : "Không đủ điều kiện";
    }

    public static bool IsLowTestAverage(StudentSubjectGrade? grade, double threshold = 5.0)
        => grade?.TestAverage.HasValue == true && grade.TestAverage.Value < threshold - 0.0001;

    /// <summary>
    /// Kiểm tra học viên vắng thi cả L1 và L2 (có dữ liệu môn học nhưng cả Thi 1, Thi 2, Thi 3 đều bỏ trống hoặc bằng 0).
    /// </summary>
    public static bool IsAbsentBothExams(StudentSubjectGrade? grade)
    {
        if (grade is null) return false;

        bool hasAnyData = grade.HasComponentMarks ||
                          grade.TestAverage.HasValue ||
                          grade.Exam1.HasValue ||
                          grade.Exam2.HasValue ||
                          grade.Exam3.HasValue ||
                          grade.Summary1.HasValue ||
                          grade.Summary2.HasValue ||
                          grade.Summary3.HasValue;
        if (!hasAnyData)
            return false;

        bool hasExam1 = grade.Exam1.HasValue && grade.Exam1.Value > 0.0001;
        bool hasExam2 = grade.Exam2.HasValue && grade.Exam2.Value > 0.0001;
        bool hasExam3 = grade.Exam3.HasValue && grade.Exam3.Value > 0.0001;
        return !hasExam1 && !hasExam2 && !hasExam3;
    }

    /// <summary>
    /// Lấy điểm TKM dùng để xét thi lại: nếu có thi L3 dùng TKM L3, nếu có thi L2 dùng TKM L2, còn lại dùng TKM L1.
    /// </summary>
    public static double? GetEffectiveTkmForRetake(StudentSubjectGrade? grade)
    {
        if (grade is null) return null;
        if (grade.Summary3.HasValue) return grade.Summary3;
        if (grade.Summary2.HasValue) return grade.Summary2;
        return grade.Summary1;
    }

    public static bool NeedsRetake(StudentSubjectGrade? grade, StudentProfile? student = null)
    {
        if (student is not null && (student.IsFlaggedDropped || student.IsWithdrawnOrDropped))
            return false;

        if (grade is null || grade.Exempted || grade.NotRegistered)
            return false;

        if (!string.IsNullOrWhiteSpace(grade.Note) &&
            (grade.Note.Contains("Bỏ học", StringComparison.OrdinalIgnoreCase) ||
             grade.Note.Contains("Nghỉ học", StringComparison.OrdinalIgnoreCase) ||
             grade.Note.Contains("Thôi học", StringComparison.OrdinalIgnoreCase) ||
             grade.Note.Contains("Rút HS", StringComparison.OrdinalIgnoreCase)))
        {
            return false;
        }

        // Điều kiện 1: Vắng thi cả L1 và L2
        if (IsAbsentBothExams(grade))
            return true;

        // Điều kiện 2: Điểm TKM < 5 (nếu có thi L2 thì dựa vào TKM L2)
        var tkm = GetEffectiveTkmForRetake(grade);
        if (tkm.HasValue && tkm.Value < 5.0 - 0.0001)
            return true;

        return false;
    }

    public static string GetRetakeReason(StudentSubjectGrade? grade)
    {
        if (grade is null) return string.Empty;
        var reasons = new List<string>();
        if (IsAbsentBothExams(grade))
            reasons.Add("Vắng thi L1 & L2");

        var tkm = GetEffectiveTkmForRetake(grade);
        if (tkm.HasValue && tkm.Value < 5.0 - 0.0001)
        {
            if (grade.Summary3.HasValue)
                reasons.Add($"TKM L3 < 5 ({tkm.Value:0.#})");
            else if (grade.Summary2.HasValue)
                reasons.Add($"TKM L2 < 5 ({tkm.Value:0.#})");
            else
                reasons.Add($"TKM L1 < 5 ({tkm.Value:0.#})");
        }
        return string.Join(", ", reasons);
    }

    public static string BuildRetakeCandidateKey(string subjectId, string studentCode)
        => $"{subjectId}|{studentCode}";

    public static List<RetakeCandidate> BuildRetakeCandidatesForSubject(
        SchoolClass sc,
        SubjectModule sub,
        ISet<string>? excludedKeys = null)
    {
        var list = new List<RetakeCandidate>();
        foreach (var st in sc.Students)
        {
            if (st.IsFlaggedDropped || st.IsWithdrawnOrDropped || !st.IsEnrolledInSemester(sub.Semester))
                continue;

            var g = sub.Grades.FirstOrDefault(x => string.Equals(x.StudentCode, st.StudentCode, StringComparison.OrdinalIgnoreCase));
            if (g is null || !NeedsRetake(g, st))
                continue;

            var key = BuildRetakeCandidateKey(sub.Id, st.StudentCode);
            bool isExcluded = excludedKeys?.Contains(key) == true;
            list.Add(new RetakeCandidate
            {
                Student = st,
                Subject = sub,
                Grade = g,
                IsLowTestAverage = IsLowTestAverage(g),
                Reason = GetRetakeReason(g),
                IsIncluded = !isExcluded
            });
        }
        return list;
    }

    public static List<RetakeCandidate> BuildRetakeCandidatesForSemesters(
        SchoolClass sc,
        IReadOnlyList<string> semesters,
        ISet<string>? excludedKeys = null)
    {
        var subjects = semesters.Count == 0
            ? sc.Subjects.OrderBy(s => SemesterCatalog.GetSemesterNumber(s.Semester)).ToList()
            : sc.Subjects
                .Where(s => semesters.Any(sem => SemesterCatalog.AreSameSemester(s.Semester, sem)))
                .OrderBy(s => SemesterCatalog.GetSemesterNumber(s.Semester))
                .ToList();

        var all = new List<RetakeCandidate>();
        foreach (var sub in subjects)
        {
            all.AddRange(BuildRetakeCandidatesForSubject(sc, sub, excludedKeys));
        }
        return all;
    }

    public static string ClassifyAcademicGpa(double? gpa)
    {
        if (!gpa.HasValue) return string.Empty;
        var v = gpa.Value;
        if (v >= 9.0) return "XS";
        if (v >= 8.0) return "Giỏi";
        if (v >= 7.0) return "Khá";
        if (v >= 5.0) return "TB";
        return "Yếu";
    }

    public static string ClassifyCourseTotalGpa(double? gpa)
    {
        if (!gpa.HasValue) return string.Empty;
        var v = gpa.Value;
        if (v >= 9.0) return "Xuất sắc";
        if (v >= 8.0) return "Giỏi";
        if (v >= 7.0) return "Khá";
        if (v >= 5.0) return "Trung bình";
        if (v >= 4.0) return "Yếu";
        return "Kém";
    }

    public static bool IsConditionalCertificateSubject(SubjectModule sub)
    {
        var n = sub.Name ?? string.Empty;
        return n.Contains("Quốc phòng", StringComparison.OrdinalIgnoreCase) ||
               n.Contains("QP_AN", StringComparison.OrdinalIgnoreCase) ||
               n.Contains("QP-AN", StringComparison.OrdinalIgnoreCase) ||
               n.Contains("GDQP", StringComparison.OrdinalIgnoreCase) ||
               n.Contains("Giáo dục thể chất", StringComparison.OrdinalIgnoreCase) ||
               n.Contains("GDTC", StringComparison.OrdinalIgnoreCase);
    }

    public static string ScoreToVietnameseWords(double? score)
    {
        if (!score.HasValue) return string.Empty;
        var rounded = Math.Round(score.Value, 1, MidpointRounding.AwayFromZero);
        if (Math.Abs(rounded - 10.0) < 0.001) return "Mười";

        int whole = (int)Math.Floor(rounded);
        int tenths = (int)Math.Round((rounded - whole) * 10);

        string[] digits = ["không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín", "mười"];
        var wholeWord = whole >= 0 && whole <= 10 ? digits[whole] : whole.ToString();
        wholeWord = char.ToUpper(wholeWord[0]) + wholeWord[1..];

        if (tenths == 0)
            return wholeWord;

        var tenthWord = tenths >= 0 && tenths <= 9 ? digits[tenths] : tenths.ToString();
        return $"{wholeWord} phẩy {tenthWord}";
    }

    public static SemesterSynthesisReport BuildSemesterSynthesis(
        SchoolClass schoolClass,
        string? semesterFilter = null,
        bool includeFlaggedDropped = false)
    {
        bool isAllSemesters = string.IsNullOrWhiteSpace(semesterFilter) ||
                              semesterFilter.Contains("Tất cả", StringComparison.OrdinalIgnoreCase) ||
                              semesterFilter.Contains("Toàn khóa", StringComparison.OrdinalIgnoreCase);

        var subjects = isAllSemesters
            ? schoolClass.Subjects.ToList()
            : schoolClass.Subjects
                .Where(s => SemesterCatalog.AreSameSemester(s.Semester, semesterFilter))
                .ToList();

        // Khi includeFlaggedDropped = false: tự động lọc bỏ HV đã Flag nghỉ từ kỳ tương ứng; ngược lại giữ lại toàn bộ để bôi màu
        var enrolledStudents = includeFlaggedDropped
            ? schoolClass.Students.ToList()
            : (isAllSemesters
                ? schoolClass.Students.Where(s => s.IsEnrolledInSemester(null)).ToList()
                : schoolClass.Students.Where(s => s.IsEnrolledInSemester(semesterFilter)).ToList());

        // Chỉ cộng tổng tín chỉ trên các môn được tính vào điểm tổng kết (bỏ qua môn tích ExcludeFromSummary)
        var countedSubjects = subjects.Where(s => !s.ExcludeFromSummary).ToList();
        var totalCredits = countedSubjects.Sum(s => s.Credits > 0 ? s.Credits : 1.0);
        var rows = new List<SemesterStudentSummary>();

        int stt = 1;
        foreach (var student in enrolledStudents)
        {
            var dict = new Dictionary<string, StudentSubjectGrade>();
            double weightedScoreSum = 0;
            double countedCredits = 0;
            double retakeCredits = 0;
            var retakeNames = new List<string>();
            bool hasAnyGrade = false;

            foreach (var sub in subjects)
            {
                var g = sub.Grades.FirstOrDefault(x => string.Equals(x.StudentCode, student.StudentCode, StringComparison.OrdinalIgnoreCase))
                        ?? new StudentSubjectGrade { StudentCode = student.StudentCode };
                dict[sub.Id] = g;

                // Môn học được đánh dấu "Không tính vào điểm tổng kết": vẫn giữ trong bảng điểm hiển thị, nhưng không cộng tín chỉ / điểm vào TBC & Tổng
                if (sub.ExcludeFromSummary)
                    continue;

                var cr = sub.Credits > 0 ? sub.Credits : 1.0;
                var eff = g.EffectiveFinalScore;
                if (eff.HasValue)
                {
                    hasAnyGrade = true;
                    weightedScoreSum += eff.Value * cr;
                    countedCredits += cr;
                    if (NeedsRetake(g, student))
                    {
                        retakeCredits += cr;
                        retakeNames.Add(sub.Name);
                    }
                }
                else if (totalCredits > 0)
                {
                    countedCredits += cr;
                }
            }

            double? gpa = null;
            if (countedSubjects.Count > 0)
            {
                var denom = totalCredits > 0 ? totalCredits : countedCredits;
                gpa = hasAnyGrade && denom > 0
                    ? Math.Round(weightedScoreSum / denom, 1, MidpointRounding.AwayFromZero)
                    : 0.0;
            }

            var rank = ClassifyAcademicGpa(gpa);
            bool isFlaggedDroppedInSem = !student.IsEnrolledInSemester(isAllSemesters ? null : semesterFilter);
            bool isEnrolledBeforeDropout = !isAllSemesters && student.IsFlaggedDropped && !isFlaggedDroppedInSem;
            string note;
            if (!string.IsNullOrWhiteSpace(student.Note))
            {
                bool isDropoutStatusMirror = isEnrolledBeforeDropout &&
                    (string.Equals(student.Note.Trim(), student.Status.Trim(), StringComparison.OrdinalIgnoreCase) ||
                     student.Note.Contains("Bỏ học từ", StringComparison.OrdinalIgnoreCase));
                note = isDropoutStatusMirror ? string.Empty : student.Note;
            }
            else if (isEnrolledBeforeDropout)
            {
                note = string.Empty;
            }
            else
            {
                note = (student.IsWithdrawnOrDropped || isFlaggedDroppedInSem) ? student.Status : string.Empty;
            }

            rows.Add(new SemesterStudentSummary
            {
                Index = stt++,
                Student = student,
                SubjectGrades = dict,
                SemesterGpa = gpa,
                AcademicRank = rank,
                ConductRank = student.ConductGrade,
                RetakeCredits = retakeCredits,
                RetakeSubjectNames = retakeNames,
                Note = note,
                IsFlaggedDroppedInSemester = isFlaggedDroppedInSem
            });
        }

        // Thống kê XLHT trên số học sinh thực học (không rút hồ sơ / thôi học và có điểm > 0 hoặc đang dự thi)
        var evaluated = rows
            .Where(r => !r.Student.IsWithdrawnOrDropped && r.SemesterGpa.HasValue && r.SubjectGrades.Values.Any(g => (g.TestAverage ?? 0) > 0 || (g.Exam1 ?? 0) > 0 || (g.Summary1 ?? 0) > 0))
            .ToList();
        var evalCount = evaluated.Count;

        string[] rankOrder = ["XS", "Giỏi", "Khá", "TB", "Yếu"];
        var stats = rankOrder.Select(rk =>
        {
            var c = evaluated.Count(e => string.Equals(e.AcademicRank, rk, StringComparison.OrdinalIgnoreCase));
            var pct = evalCount > 0 ? Math.Round(c * 100.0 / evalCount, 2) : 0.0;
            return new ClassificationStatRow
            {
                RankCode = rk,
                Count = c,
                Percentage = pct
            };
        }).ToList();

        // Nhóm danh sách thi lại theo từng môn học đánh số La Mã
        var retakeGroups = new List<RetakeSubjectGroup>();
        int romanIdx = 1;
        foreach (var sub in subjects)
        {
            var retakeStudents = new List<(StudentProfile, StudentSubjectGrade)>();
            foreach (var st in enrolledStudents)
            {
                if (!st.IsEnrolledInSemester(sub.Semester) || st.IsWithdrawnOrDropped) continue;
                var g = sub.Grades.FirstOrDefault(x => string.Equals(x.StudentCode, st.StudentCode, StringComparison.OrdinalIgnoreCase));
                if (g is not null && NeedsRetake(g, st))
                {
                    retakeStudents.Add((st, g));
                }
            }

            if (retakeStudents.Count > 0)
            {
                retakeGroups.Add(new RetakeSubjectGroup
                {
                    RomanIndex = ToRoman(romanIdx++),
                    Subject = sub,
                    Students = retakeStudents
                });
            }
        }

        return new SemesterSynthesisReport
        {
            SemesterTitle = string.IsNullOrWhiteSpace(semesterFilter) ? "Toàn khóa" : semesterFilter,
            Subjects = subjects,
            Rows = rows,
            ClassificationStats = stats,
            EvaluatedStudentCount = evalCount,
            RetakeGroups = retakeGroups
        };
    }

    public static string ToRoman(int number)
    {
        if (number <= 0) return "I";
        (int Value, string Numeral)[] map =
        [
            (50, "L"), (40, "XL"), (10, "X"), (9, "IX"),
            (5, "V"), (4, "IV"), (1, "I")
        ];
        var sb = new System.Text.StringBuilder();
        foreach (var (val, num) in map)
        {
            while (number >= val)
            {
                sb.Append(num);
                number -= val;
            }
        }
        return sb.ToString();
    }

    public static string CleanLegacyVietnamese(string? text)
    {
        if (string.IsNullOrEmpty(text)) return string.Empty;
        return text
            .Replace("§éc lËp - Tù do - H¹nh phóc", "Độc lập - Tự do - Hạnh phúc")
            .Replace("Tæng sè", "Tổng số")
            .Replace("häc sinh", "học sinh")
            .Replace("Chó ý:", "Chú ý:")
            .Replace("Hä vµ tªn", "Họ và tên")
            .Replace("§Ò sè", "Đề số")
            .Replace("Ký tªn", "Ký tên")
            .Replace("§iÓm", "Điểm")
            .Replace("Ghi chó", "Ghi chú");
    }
}
