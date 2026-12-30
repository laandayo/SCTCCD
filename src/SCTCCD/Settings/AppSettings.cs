using System.Security.Cryptography;
using System.Text;

namespace SCTCCD.Settings;

public sealed class AppSettings
{
    public string Theme { get; set; } = "Light";
    public double BaseFontSize { get; set; } = 13.5;
    public bool SidebarCollapsed { get; set; } = false;
    public bool SkipIntroAnimation { get; set; } = false;

    // Thông tin đơn vị hành chính mặc định khi xuất biểu mẫu (File 2)
    public string GoverningBody { get; set; } = "ỦY BAN NHÂN DÂN TỈNH QUẢNG TRỊ";
    public string SchoolName { get; set; } = "TRƯỜNG CAO ĐẲNG KỸ THUẬT CÔNG - NÔNG NGHIỆP";
    public string ProvinceName { get; set; } = "Quảng Trị";
    public string PrincipalName { get; set; } = "ThS. Đào Hoài Linh";
    public string VicePrincipalName { get; set; } = "ThS. Nguyễn Viết Lâm";
    public string TrainingHeadName { get; set; } = "TS. Hoàng Bích Thủy";
    public string DepartmentHeadName { get; set; } = "";
    public string CompilerName { get; set; } = "";

    // Quy chế tính điểm mặc định
    public double TestWeight { get; set; } = 0.4;
    public double ExamWeight { get; set; } = 0.6;
    public double MinEligibleTestAverage { get; set; } = 5.0;
    public double MaxAllowedAbsencePercent { get; set; } = 20.0;

    public string LastWorkspacePath { get; set; } = string.Empty;

    // Cấu hình kết nối Cơ sở dữ liệu SQL Server (Mật khẩu SQL Login được mã hóa AES-256 theo máy/người dùng khi lưu)
    public string StorageMode { get; set; } = "LocalJson"; // "LocalJson" hoặc "SqlServer"
    public string SqlServerInstance { get; set; } = @".\SQLEXPRESS";
    public string SqlDatabaseName { get; set; } = "SCTCCD_DB";
    public bool SqlUseWindowsAuth { get; set; } = true;
    public string SqlUsername { get; set; } = string.Empty;
    public string SqlEncryptedPassword { get; set; } = string.Empty;
    public bool SqlTrustServerCertificate { get; set; } = true;
    public int SqlConnectionTimeoutSeconds { get; set; } = 10;

    // Bảng ánh xạ Khóa -> Niên khóa mặc định (cho phép người dùng chỉnh sửa & áp dụng hàng loạt)
    public Dictionary<string, string> CohortAcademicYearMap { get; set; } = Models.CohortCatalogHelper.CreateDefaultCohortYearMap();

    // Lưu lại các lựa chọn (khóa, ngành, kỳ, danh sách lớp đã chọn) của lần Xuất/In Tổng hợp KQHT & RL gần nhất
    public AcademicConductExportPreferences LastAcademicConductExport { get; set; } = new();
}

public sealed class AcademicConductExportPreferences
{
    public bool HasSavedState { get; set; }
    public string SemesterTag { get; set; } = "AUTO";
    public string CohortFilter { get; set; } = "ALL";
    public string DepartmentFilter { get; set; } = "ALL";
    public List<string> SelectedClassIds { get; set; } = new();
    public Dictionary<string, int> PerClassSemesters { get; set; } = new();
}

/// <summary>
/// Mã hóa / giải mã mật khẩu SQL Login theo MachineName + UserName (AES-256-CBC + random IV)
/// để tự động đăng nhập lại ở các lần mở phần mềm sau mà không lưu mật khẩu chữ thường.
/// </summary>
public static class SqlSecretProtector
{
    private static byte[] DeriveKey()
    {
        var material = $"{Environment.MachineName}|{Environment.UserName}|SCTCCD_SQL_KEY_v1";
        return SHA256.HashData(Encoding.UTF8.GetBytes(material));
    }

    public static string Protect(string? plainText)
    {
        if (string.IsNullOrEmpty(plainText))
            return string.Empty;

        using var aes = Aes.Create();
        aes.Key = DeriveKey();
        aes.GenerateIV();
        aes.Mode = CipherMode.CBC;
        aes.Padding = PaddingMode.PKCS7;

        var plainBytes = Encoding.UTF8.GetBytes(plainText);
        using var encryptor = aes.CreateEncryptor();
        var cipherBytes = encryptor.TransformFinalBlock(plainBytes, 0, plainBytes.Length);

        var combined = new byte[aes.IV.Length + cipherBytes.Length];
        Buffer.BlockCopy(aes.IV, 0, combined, 0, aes.IV.Length);
        Buffer.BlockCopy(cipherBytes, 0, combined, aes.IV.Length, cipherBytes.Length);
        return Convert.ToBase64String(combined);
    }

    public static string Unprotect(string? protectedBase64)
    {
        if (string.IsNullOrWhiteSpace(protectedBase64))
            return string.Empty;

        try
        {
            var combined = Convert.FromBase64String(protectedBase64.Trim());
            if (combined.Length <= 16)
                return string.Empty;

            using var aes = Aes.Create();
            aes.Key = DeriveKey();
            aes.Mode = CipherMode.CBC;
            aes.Padding = PaddingMode.PKCS7;

            var iv = new byte[16];
            Buffer.BlockCopy(combined, 0, iv, 0, 16);
            aes.IV = iv;

            var cipherBytes = new byte[combined.Length - 16];
            Buffer.BlockCopy(combined, 16, cipherBytes, 0, cipherBytes.Length);

            using var decryptor = aes.CreateDecryptor();
            var plainBytes = decryptor.TransformFinalBlock(cipherBytes, 0, cipherBytes.Length);
            return Encoding.UTF8.GetString(plainBytes);
        }
        catch
        {
            return string.Empty;
        }
    }
}
