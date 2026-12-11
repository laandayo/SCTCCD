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
}
