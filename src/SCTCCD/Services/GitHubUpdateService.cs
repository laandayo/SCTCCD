using System.Diagnostics;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;

namespace SCTCCD.Services;

public sealed class UpdateCheckResult
{
    public bool IsUpdateAvailable { get; init; }
    public bool HasNoReleasesYet { get; init; }
    public string CurrentVersion { get; init; } = AppMetadata.Version;
    public string LatestVersion { get; init; } = AppMetadata.Version;
    public string ReleaseTitle { get; init; } = string.Empty;
    public string ReleaseNotes { get; init; } = string.Empty;
    public string AssetName { get; init; } = string.Empty;
    public string DownloadUrl { get; init; } = string.Empty;
    public long AssetSizeBytes { get; init; }
    public string StatusMessage { get; init; } = string.Empty;

    public string AssetSizeFormatted => AssetSizeBytes <= 0
        ? "Không rõ dung lượng"
        : $"{AssetSizeBytes / (1024.0 * 1024.0):F2} MB";
}

public sealed class GitHubUpdateService
{
    private readonly HttpClient _httpClient;

    public GitHubUpdateService(HttpClient? httpClient = null)
    {
        _httpClient = httpClient ?? CreateDefaultClient();
    }

    private static HttpClient CreateDefaultClient()
    {
        var client = new HttpClient { Timeout = TimeSpan.FromSeconds(25) };
        client.DefaultRequestHeaders.UserAgent.Add(
            new ProductInfoHeaderValue(AppMetadata.AppShortCode, AppMetadata.Version));
        client.DefaultRequestHeaders.Accept.Add(
            new MediaTypeWithQualityHeaderValue("application/vnd.github+json"));
        return client;
    }

    public async Task<UpdateCheckResult> CheckForUpdatesAsync(
        string? ownerOverride = null,
        string? repoOverride = null,
        string? currentVersionOverride = null,
        CancellationToken ct = default)
    {
        var owner = string.IsNullOrWhiteSpace(ownerOverride) ? AppMetadata.GitHubOwner : ownerOverride;
        var repo = string.IsNullOrWhiteSpace(repoOverride) ? AppMetadata.GitHubRepo : repoOverride;
        var currentVer = string.IsNullOrWhiteSpace(currentVersionOverride) ? AppMetadata.Version : currentVersionOverride;

        try
        {
            var latestUrl = $"https://api.github.com/repos/{owner}/{repo}/releases/latest";
            using var resp = await _httpClient.GetAsync(latestUrl, ct);

            JsonElement releaseJson;

            if (resp.StatusCode == HttpStatusCode.NotFound)
            {
                var listUrl = $"https://api.github.com/repos/{owner}/{repo}/releases?per_page=5";
                using var listResp = await _httpClient.GetAsync(listUrl, ct);
                if (listResp.StatusCode == HttpStatusCode.NotFound || !listResp.IsSuccessStatusCode)
                {
                    return new UpdateCheckResult
                    {
                        HasNoReleasesYet = true,
                        CurrentVersion = currentVer,
                        LatestVersion = currentVer,
                        StatusMessage = $"Kho lưu trữ {owner}/{repo} hiện chưa có bản phát hành (GitHub Release) nào."
                    };
                }

                using var listDoc = JsonDocument.Parse(await listResp.Content.ReadAsStringAsync(ct));
                if (listDoc.RootElement.ValueKind != JsonValueKind.Array || listDoc.RootElement.GetArrayLength() == 0)
                {
                    return new UpdateCheckResult
                    {
                        HasNoReleasesYet = true,
                        CurrentVersion = currentVer,
                        LatestVersion = currentVer,
                        StatusMessage = $"Kho lưu trữ {owner}/{repo} hiện chưa đăng bản phát hành nào."
                    };
                }

                releaseJson = listDoc.RootElement[0].Clone();
            }
            else
            {
                resp.EnsureSuccessStatusCode();
                using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync(ct));
                releaseJson = doc.RootElement.Clone();
            }

            var tagName = releaseJson.TryGetProperty("tag_name", out var tagProp)
                ? tagProp.GetString() ?? currentVer
                : currentVer;
            var latestClean = NormalizeVersionString(tagName);
            var isNewer = CompareSemanticVersions(latestClean, NormalizeVersionString(currentVer)) > 0;

            var title = releaseJson.TryGetProperty("name", out var nameProp)
                ? nameProp.GetString() ?? tagName
                : tagName;
            var body = releaseJson.TryGetProperty("body", out var bodyProp)
                ? bodyProp.GetString() ?? string.Empty
                : string.Empty;

            string assetName = string.Empty;
            string downloadUrl = string.Empty;
            long assetSize = 0;

            if (releaseJson.TryGetProperty("assets", out var assetsProp) && assetsProp.ValueKind == JsonValueKind.Array)
            {
                // Prefer Setup.exe, then Portable .exe, then .zip
                var assets = assetsProp.EnumerateArray().ToList();
                var chosen = assets.FirstOrDefault(a => GetStr(a, "name").Contains("Setup", StringComparison.OrdinalIgnoreCase) && GetStr(a, "name").EndsWith(".exe", StringComparison.OrdinalIgnoreCase));
                if (chosen.ValueKind == JsonValueKind.Undefined)
                    chosen = assets.FirstOrDefault(a => GetStr(a, "name").EndsWith(".exe", StringComparison.OrdinalIgnoreCase));
                if (chosen.ValueKind == JsonValueKind.Undefined)
                    chosen = assets.FirstOrDefault(a => GetStr(a, "name").EndsWith(".zip", StringComparison.OrdinalIgnoreCase));

                if (chosen.ValueKind != JsonValueKind.Undefined)
                {
                    assetName = GetStr(chosen, "name");
                    downloadUrl = GetStr(chosen, "browser_download_url");
                    if (chosen.TryGetProperty("size", out var sz) && sz.TryGetInt64(out var s))
                        assetSize = s;
                }
            }

            return new UpdateCheckResult
            {
                IsUpdateAvailable = isNewer && !string.IsNullOrWhiteSpace(downloadUrl),
                CurrentVersion = currentVer,
                LatestVersion = latestClean,
                ReleaseTitle = title,
                ReleaseNotes = body,
                AssetName = assetName,
                DownloadUrl = downloadUrl,
                AssetSizeBytes = assetSize,
                StatusMessage = isNewer
                    ? $"Phát hiện phiên bản mới v{latestClean}! Sẵn sàng tải về và cập nhật."
                    : $"Bạn đang sử dụng phiên bản mới nhất (v{currentVer})."
            };
        }
        catch (Exception ex)
        {
            return new UpdateCheckResult
            {
                CurrentVersion = currentVer,
                LatestVersion = currentVer,
                StatusMessage = $"Không thể kiểm tra cập nhật: {ex.Message}"
            };
        }
    }

    public async Task DownloadAndApplyUpdateAsync(
        UpdateCheckResult update,
        IProgress<(double Percent, string Detail)>? progress = null,
        CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(update.DownloadUrl))
            throw new InvalidOperationException("Không tìm thấy đường dẫn tải gói cập nhật.");

        var tempDir = Path.Combine(Path.GetTempPath(), $"{AppMetadata.AppShortCode}_AutoUpdate");
        Directory.CreateDirectory(tempDir);

        var fileName = string.IsNullOrWhiteSpace(update.AssetName) ? $"{AppMetadata.AppShortCode}.exe" : update.AssetName;
        var targetFile = Path.Combine(tempDir, fileName);

        using (var resp = await _httpClient.GetAsync(update.DownloadUrl, HttpCompletionOption.ResponseHeadersRead, ct))
        {
            resp.EnsureSuccessStatusCode();
            var totalBytes = resp.Content.Headers.ContentLength ?? update.AssetSizeBytes;

            await using var netStream = await resp.Content.ReadAsStreamAsync(ct);
            await using var fileStream = new FileStream(targetFile, FileMode.Create, FileAccess.Write, FileShare.None, 81920, true);

            var buffer = new byte[81920];
            long downloaded = 0;
            int read;
            while ((read = await netStream.ReadAsync(buffer, ct)) > 0)
            {
                await fileStream.WriteAsync(buffer.AsMemory(0, read), ct);
                downloaded += read;

                if (totalBytes > 0)
                {
                    var pct = Math.Min(100.0, downloaded * 100.0 / totalBytes);
                    var mbDone = downloaded / (1024.0 * 1024.0);
                    var mbTotal = totalBytes / (1024.0 * 1024.0);
                    progress?.Report((pct, $"{mbDone:F2} MB / {mbTotal:F2} MB ({pct:F0}%)"));
                }
                else
                {
                    var mbDone = downloaded / (1024.0 * 1024.0);
                    progress?.Report((50, $"Đã tải {mbDone:F2} MB..."));
                }
            }
        }

        progress?.Report((100, "Tải hoàn tất. Đang khởi chạy nâng cấp..."));

        if (fileName.Contains("Setup", StringComparison.OrdinalIgnoreCase) && fileName.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
        {
            Process.Start(new ProcessStartInfo
            {
                FileName = targetFile,
                UseShellExecute = true
            });
#if WINDOWS
            System.Windows.Application.Current?.Dispatcher.Invoke(() => System.Windows.Application.Current.Shutdown());
#endif
            return;
        }

        var currentPid = Environment.ProcessId;
        var appDir = AppContext.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar);
        var currentExe = Process.GetCurrentProcess().MainModule?.FileName ?? Path.Combine(appDir, $"{AppMetadata.AppShortCode}.exe");
        var psScriptPath = Path.Combine(tempDir, "apply_update.ps1");

        var isZip = fileName.EndsWith(".zip", StringComparison.OrdinalIgnoreCase);
        var script = isZip
            ? $@"
$ErrorActionPreference = 'SilentlyContinue'
Wait-Process -Id {currentPid} -Timeout 30
$extractDir = Join-Path '{tempDir}' 'extracted'
if (Test-Path $extractDir) {{ Remove-Item $extractDir -Recurse -Force }}
Expand-Archive -Path '{targetFile}' -DestinationPath $extractDir -Force
Get-ChildItem -Path $extractDir -Recurse -File | Where-Object {{ $_.Name -ne 'settings.json' }} | ForEach-Object {{
    $rel = $_.FullName.Substring($extractDir.Length).TrimStart('\','/')
    $dest = Join-Path '{appDir}' $rel
    $destDir = Split-Path $dest -Parent
    if (!(Test-Path $destDir)) {{ New-Item -ItemType Directory -Path $destDir -Force | Out-Null }}
    Copy-Item $_.FullName -Destination $dest -Force
}}
Start-Process -FilePath '{currentExe}'
"
            : $@"
$ErrorActionPreference = 'SilentlyContinue'
Wait-Process -Id {currentPid} -Timeout 30
Copy-Item -Path '{targetFile}' -Destination '{currentExe}' -Force
Start-Process -FilePath '{currentExe}'
";

        await File.WriteAllTextAsync(psScriptPath, script, ct);

        Process.Start(new ProcessStartInfo
        {
            FileName = "powershell.exe",
            Arguments = $"-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"{psScriptPath}\"",
            UseShellExecute = false,
            CreateNoWindow = true
        });

#if WINDOWS
        System.Windows.Application.Current?.Dispatcher.Invoke(() => System.Windows.Application.Current.Shutdown());
#endif
    }

    public static string NormalizeVersionString(string raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return "0.0.0";
        var s = raw.Trim();
        if (s.StartsWith('v') || s.StartsWith('V'))
            s = s[1..];
        var dashIdx = s.IndexOf('-');
        if (dashIdx > 0)
            s = s[..dashIdx];
        return s.Trim();
    }

    public static int CompareSemanticVersions(string v1, string v2)
    {
        var p1 = NormalizeVersionString(v1).Split('.', StringSplitOptions.RemoveEmptyEntries);
        var p2 = NormalizeVersionString(v2).Split('.', StringSplitOptions.RemoveEmptyEntries);
        var len = Math.Max(p1.Length, p2.Length);
        for (int i = 0; i < len; i++)
        {
            int n1 = i < p1.Length && int.TryParse(p1[i], out var a) ? a : 0;
            int n2 = i < p2.Length && int.TryParse(p2[i], out var b) ? b : 0;
            if (n1 != n2) return n1.CompareTo(n2);
        }
        return 0;
    }

    private static string GetStr(JsonElement el, string prop)
        => el.TryGetProperty(prop, out var p) ? p.GetString() ?? string.Empty : string.Empty;
}
