using System.IO;
using System.Text.Json;

namespace SCTCCD.Settings;

public sealed class AppSettingsService
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true,
        PropertyNameCaseInsensitive = true
    };

    public string SettingsFilePath { get; }

    public AppSettings Current { get; private set; } = new();

    public AppSettingsService(string? customPath = null)
    {
        var baseDir = AppContext.BaseDirectory;
        SettingsFilePath = string.IsNullOrWhiteSpace(customPath)
            ? Path.Combine(baseDir, "settings.json")
            : customPath;
    }

    public AppSettings Load()
    {
        try
        {
            if (File.Exists(SettingsFilePath))
            {
                var json = File.ReadAllText(SettingsFilePath);
                var parsed = JsonSerializer.Deserialize<AppSettings>(json, JsonOptions);
                if (parsed is not null)
                {
                    Current = parsed;
                    return Current;
                }
            }
        }
        catch
        {
            // Fallback to default settings if corrupted
        }

        Current = new AppSettings();
        return Current;
    }

    public void Save(AppSettings? settings = null)
    {
        if (settings is not null)
            Current = settings;

        try
        {
            var dir = Path.GetDirectoryName(SettingsFilePath);
            if (!string.IsNullOrEmpty(dir))
                Directory.CreateDirectory(dir);

            var json = JsonSerializer.Serialize(Current, JsonOptions);
            File.WriteAllText(SettingsFilePath, json);
        }
        catch
        {
            // Non-fatal if read-only media
        }
    }
}
