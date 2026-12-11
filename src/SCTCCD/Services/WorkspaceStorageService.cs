using System.IO;
using System.Text.Json;
using SCTCCD.Models;

namespace SCTCCD.Services;

public sealed class WorkspaceStorageService
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true,
        PropertyNameCaseInsensitive = true
    };

    public string DefaultWorkspacePath { get; }

    public WorkspaceStorageService(string? customPath = null)
    {
        if (!string.IsNullOrWhiteSpace(customPath))
        {
            DefaultWorkspacePath = customPath;
            return;
        }

        var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        var folder = string.IsNullOrWhiteSpace(localAppData)
            ? Path.Combine(AppContext.BaseDirectory, "Data")
            : Path.Combine(localAppData, AppMetadata.AppShortCode);
        Directory.CreateDirectory(folder);
        DefaultWorkspacePath = Path.Combine(folder, "workspace_data.json");
    }

    public CohortWorkspace Load(string? filePath = null)
    {
        var target = string.IsNullOrWhiteSpace(filePath) ? DefaultWorkspacePath : filePath;
        try
        {
            if (File.Exists(target))
            {
                var json = File.ReadAllText(target);
                var ws = JsonSerializer.Deserialize<CohortWorkspace>(json, JsonOptions);
                if (ws is not null)
                    return ws;
            }
        }
        catch
        {
            // Ignore and return new
        }

        return new CohortWorkspace();
    }

    public void Save(CohortWorkspace workspace, string? filePath = null)
    {
        var target = string.IsNullOrWhiteSpace(filePath) ? DefaultWorkspacePath : filePath;
        workspace.LastUpdatedUtc = DateTime.UtcNow;
        var dir = Path.GetDirectoryName(target);
        if (!string.IsNullOrEmpty(dir))
            Directory.CreateDirectory(dir);

        var json = JsonSerializer.Serialize(workspace, JsonOptions);
        File.WriteAllText(target, json);
    }
}
