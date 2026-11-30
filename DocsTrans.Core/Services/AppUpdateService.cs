using System.Diagnostics;
using System.Net.Http;
using System.Text.Json;

namespace DocsTrans.Core.Services;

public sealed record UpdateInfo(
    string LatestVersionTag,
    string DownloadUrl,
    string ReleaseNotes,
    string ReleasePageUrl
);

public sealed class AppUpdateService
{
    private const string LatestReleaseApiUrl = "https://api.github.com/repos/nguyxntanphat-cd/DocsTrans/releases/latest";

    private static readonly HttpClient Http = CreateHttpClient();

    private static HttpClient CreateHttpClient()
    {
        var client = new HttpClient
        {
            Timeout = TimeSpan.FromSeconds(15)
        };
        client.DefaultRequestHeaders.UserAgent.ParseAdd("DocsTrans-Updater/1.0");
        client.DefaultRequestHeaders.Accept.ParseAdd("application/vnd.github+json");
        return client;
    }

    public static bool IsNewerVersion(string? tagName, Version currentVersion)
    {
        if (string.IsNullOrWhiteSpace(tagName))
        {
            return false;
        }

        var cleaned = tagName.Trim().TrimStart('v', 'V');
        int dashIdx = cleaned.IndexOf('-');
        if (dashIdx >= 0)
        {
            cleaned = cleaned[..dashIdx];
        }

        if (!Version.TryParse(cleaned, out var latest))
        {
            return false;
        }

        var normCurrent = new Version(
            Math.Max(0, currentVersion.Major),
            Math.Max(0, currentVersion.Minor),
            Math.Max(0, currentVersion.Build));

        var normLatest = new Version(
            Math.Max(0, latest.Major),
            Math.Max(0, latest.Minor),
            Math.Max(0, latest.Build));

        return normLatest > normCurrent;
    }

    public async Task<UpdateInfo?> CheckForUpdateAsync(Version currentVersion, CancellationToken ct = default)
    {
        using var response = await Http.GetAsync(LatestReleaseApiUrl, ct);
        response.EnsureSuccessStatusCode();

        await using var stream = await response.Content.ReadAsStreamAsync(ct);
        using var doc = await JsonDocument.ParseAsync(stream, cancellationToken: ct);
        var root = doc.RootElement;

        var tagName = root.TryGetProperty("tag_name", out var tagEl) ? tagEl.GetString() : null;
        if (!IsNewerVersion(tagName, currentVersion))
        {
            return null;
        }

        string? downloadUrl = null;
        if (root.TryGetProperty("assets", out var assetsEl) && assetsEl.ValueKind == JsonValueKind.Array)
        {
            foreach (var asset in assetsEl.EnumerateArray())
            {
                var name = asset.TryGetProperty("name", out var nEl) ? nEl.GetString() : null;
                if (string.Equals(name, "DocsTrans.exe", StringComparison.OrdinalIgnoreCase))
                {
                    downloadUrl = asset.TryGetProperty("browser_download_url", out var urlEl)
                        ? urlEl.GetString()
                        : null;
                    break;
                }
            }
        }

        if (string.IsNullOrWhiteSpace(downloadUrl))
        {
            return null;
        }

        var notes = root.TryGetProperty("body", out var bodyEl) ? bodyEl.GetString() ?? string.Empty : string.Empty;
        var htmlUrl = root.TryGetProperty("html_url", out var htmlEl) ? htmlEl.GetString() ?? string.Empty : string.Empty;

        return new UpdateInfo(tagName!, downloadUrl, notes, htmlUrl);
    }

    public async Task DownloadAndApplyUpdateAsync(
        string downloadUrl,
        string currentExePath,
        IProgress<int>? progressPercent = null,
        CancellationToken ct = default)
    {
        var tempExePath = Path.Combine(Path.GetTempPath(), $"DocsTrans_Update_{Guid.NewGuid():N}.exe");

        using (var response = await Http.GetAsync(downloadUrl, HttpCompletionOption.ResponseHeadersRead, ct))
        {
            response.EnsureSuccessStatusCode();
            var totalBytes = response.Content.Headers.ContentLength ?? -1L;

            await using var contentStream = await response.Content.ReadAsStreamAsync(ct);
            await using var fileStream = new FileStream(tempExePath, FileMode.Create, FileAccess.Write, FileShare.None, 81920, true);

            var buffer = new byte[81920];
            long totalRead = 0;
            int bytesRead;

            while ((bytesRead = await contentStream.ReadAsync(buffer, ct)) > 0)
            {
                await fileStream.WriteAsync(buffer.AsMemory(0, bytesRead), ct);
                totalRead += bytesRead;

                if (totalBytes > 0)
                {
                    int pct = (int)Math.Clamp(totalRead * 100 / totalBytes, 0, 100);
                    progressPercent?.Report(pct);
                }
            }
        }

        if (!File.Exists(tempExePath) || new FileInfo(tempExePath).Length == 0)
        {
            throw new InvalidOperationException("Tải file cập nhật thất bại (file trống).");
        }

        var scriptPath = Path.Combine(Path.GetTempPath(), $"DocsTrans_ApplyUpdate_{Guid.NewGuid():N}.cmd");
        var scriptContent = $"""
            @echo off
            chcp 65001 >nul
            set "SRC={tempExePath}"
            set "DST={currentExePath}"
            for /L %%i in (1,1,20) do (
                ping -n 2 127.0.0.1 >nul
                move /Y "%SRC%" "%DST%" >nul 2>&1
                if not errorlevel 1 (
                    start "" "%DST%"
                    del "%~f0" >nul 2>&1
                    exit /b 0
                )
            )
            exit /b 1
            """;

        await File.WriteAllTextAsync(scriptPath, scriptContent, ct);

        Process.Start(new ProcessStartInfo
        {
            FileName = "cmd.exe",
            Arguments = $"/c \"{scriptPath}\"",
            CreateNoWindow = true,
            UseShellExecute = false
        });
    }
}
