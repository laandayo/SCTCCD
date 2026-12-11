using System.Reflection;

namespace SCTCCD;

public static class AppMetadata
{
    private static readonly IReadOnlyDictionary<string, string> Values = LoadMetadata();

    public static string AppName => Get("AppName", "SCTCCD");
    public static string AppShortCode => Get("AppShortCode", "SCTCCD");
    public static string AuthorLabel => Get("AppAuthorLabel", "Made by PT Khánh Lân");
    public static string WindowTagline => Get("AppWindowTagline", "Quản lý điểm & Biểu mẫu đào tạo");
    public static string Description => Get("AppDescription", "");
    public static string Version => Get("AppVersion", "1.0.0");
    public static string VersionTag => $"v{Version}";
    public static string Company => Get("AppCompany", "SCTCCD Tools");
    public static string GitHubOwner => Get("GitHubOwner", "laandayo");
    public static string GitHubRepo => Get("GitHubRepo", "SCTCCD");
    public static string WindowTitle => $"{AppName} ({VersionTag}) — {WindowTagline}";
    public static string RepositoryUrl => $"https://github.com/{GitHubOwner}/{GitHubRepo}";

    private static IReadOnlyDictionary<string, string> LoadMetadata()
    {
        var asm = typeof(AppMetadata).Assembly;
        return asm.GetCustomAttributes<AssemblyMetadataAttribute>()
            .Where(a => !string.IsNullOrWhiteSpace(a.Key))
            .GroupBy(a => a.Key, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.Last().Value ?? string.Empty, StringComparer.OrdinalIgnoreCase);
    }

    private static string Get(string key, string fallback)
        => Values.TryGetValue(key, out var val) && !string.IsNullOrWhiteSpace(val) ? val : fallback;
}
