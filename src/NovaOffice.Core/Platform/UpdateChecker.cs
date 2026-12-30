using System.Text.Json;
using NovaOffice.Core.Storage;

namespace NovaOffice.Core.Platform;

public sealed record UpdateInfo(string Version, string Page);

/// <summary>
/// Pregunta a GitHub cuál es la última versión publicada. No envía ningún dato del usuario ni descarga nada:
/// sólo se avisa, y es el usuario quien abre la página.
/// </summary>
public static class UpdateChecker
{
    private const string Repository = "trinidadretm-debug/NovaOffice-Suite";

    public static async Task<UpdateInfo?> CheckAsync(Version current, HttpMessageHandler? handler = null, CancellationToken ct = default)
    {
        try
        {
            using var http = handler is null ? new HttpClient() : new HttpClient(handler, disposeHandler: false);
            http.Timeout = TimeSpan.FromSeconds(10);
            http.DefaultRequestHeaders.UserAgent.ParseAdd("NovaOffice");
            http.DefaultRequestHeaders.Accept.ParseAdd("application/vnd.github+json");
            return Newer(await http.GetStringAsync($"https://api.github.com/repos/{Repository}/releases/latest", ct).ConfigureAwait(false), current);
        }
        catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or JsonException or InvalidOperationException)
        {
            AppLog.Info("No se pudo consultar si hay una versión nueva: " + ex.Message);
            return null;
        }
    }

    internal static UpdateInfo? Newer(string json, Version current)
    {
        using var doc = JsonDocument.Parse(json);
        if (!doc.RootElement.TryGetProperty("tag_name", out var tag) || !Version.TryParse(tag.GetString()?.TrimStart('v', 'V'), out var latest)) return null;
        Version Three(Version v) => new(v.Major, v.Minor, Math.Max(0, v.Build));
        return Three(latest) > Three(current) ? new UpdateInfo(Three(latest).ToString(), $"https://github.com/{Repository}/releases/latest") : null;
    }
}
