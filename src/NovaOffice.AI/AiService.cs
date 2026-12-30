using System.Security.Cryptography;
using System.Text;
using NovaOffice.Core.Data;

namespace NovaOffice.AI;

/// <summary>Proveedor preconfigurado: nombre visible, dirección y si funciona sin internet.</summary>
public sealed record AiProviderPreset(string Name, string Endpoint, bool IsLocal, bool NeedsKey, string Hint)
{
    public static readonly IReadOnlyList<AiProviderPreset> All = new[]
    {
        new AiProviderPreset("Ollama", "http://localhost:11434/v1", true, false, "Local y gratuito. Instale Ollama y ejecute, por ejemplo: ollama pull llama3.1:8b"),
        new AiProviderPreset("LM Studio", "http://localhost:1234/v1", true, false, "Local. En LM Studio, cargue un modelo y active el servidor local (Developer > Start Server)."),
        new AiProviderPreset("OpenAI", "https://api.openai.com/v1", false, true, "En la nube, con su propia clave de API. El texto se envía a OpenAI."),
        new AiProviderPreset("Anthropic", "https://api.anthropic.com/v1", false, true, "En la nube (Claude), con su propia clave de API. El texto se envía a Anthropic."),
        new AiProviderPreset("OpenRouter", "https://openrouter.ai/api/v1", false, true, "En la nube, acceso a muchos modelos con una sola clave. El texto se envía a OpenRouter."),
        new AiProviderPreset("Otro compatible", "http://localhost:8080/v1", false, false, "Cualquier servidor con API compatible con OpenAI (/v1/chat/completions)."),
    };

    /// <summary>
    /// El texto no sale del equipo: lo decide la dirección, no el nombre del proveedor. Los modelos «cloud» de
    /// Ollama se piden a este equipo, pero se ejecutan en sus servidores.
    /// </summary>
    public static bool StaysOnThisPc(string provider, string endpoint, string model)
    {
        var address = string.IsNullOrWhiteSpace(endpoint) ? Find(provider).Endpoint : endpoint.Trim();
        return Uri.TryCreate(address, UriKind.Absolute, out var uri) && uri.IsLoopback
               && !model.Trim().EndsWith("-cloud", StringComparison.OrdinalIgnoreCase) && !model.Trim().EndsWith(":cloud", StringComparison.OrdinalIgnoreCase);
    }

    public static AiProviderPreset Find(string name) => All.FirstOrDefault(p => p.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) ?? All[0];
}

/// <summary>La clave de API se guarda cifrada para el usuario de Windows (DPAPI): nunca en texto plano.</summary>
public static class SecretProtector
{
    private const string Prefix = "dpapi:";

    public static string Protect(string plain)
    {
        if (string.IsNullOrEmpty(plain)) return "";
        var data = ProtectedData.Protect(Encoding.UTF8.GetBytes(plain), Encoding.UTF8.GetBytes("NovaOffice.AI"), DataProtectionScope.CurrentUser);
        return Prefix + Convert.ToBase64String(data);
    }

    public static string Unprotect(string stored)
    {
        if (string.IsNullOrEmpty(stored)) return "";
        if (!stored.StartsWith(Prefix, StringComparison.Ordinal)) return stored;
        try
        {
            var data = ProtectedData.Unprotect(Convert.FromBase64String(stored[Prefix.Length..]), Encoding.UTF8.GetBytes("NovaOffice.AI"), DataProtectionScope.CurrentUser);
            return Encoding.UTF8.GetString(data);
        }
        catch (Exception ex) when (ex is CryptographicException or FormatException)
        {
            return "";
        }
    }
}

/// <summary>Estado del asistente que se muestra en el panel.</summary>
public sealed record AiStatus(bool Available, string Message, IReadOnlyList<string> Models);

/// <summary>
/// Punto de acceso al modelo de lenguaje configurado. Si no hay modelo disponible lanza
/// <see cref="AiUnavailableException"/> con un aviso claro; el resto de la suite sigue funcionando.
/// </summary>
public sealed class AiService
{
    private readonly Func<AppSettings> _settings;
    private readonly HttpClient _http;
    private readonly Func<HttpClient, AppSettings, IChatProvider>? _factory;

    public AiService(Func<AppSettings> settings, HttpClient? http = null, Func<HttpClient, AppSettings, IChatProvider>? factory = null)
    {
        _settings = settings;
        _http = http ?? new HttpClient { Timeout = TimeSpan.FromMinutes(10) };
        _factory = factory;
    }

    public AppSettings Settings => _settings();
    public AiProviderPreset Preset => AiProviderPreset.Find(Settings.AiProvider);
    public bool IsLocal => AiProviderPreset.StaysOnThisPc(Settings.AiProvider, Settings.AiEndpoint, Settings.AiModel);
    public string ModelName => Settings.AiModel;
    public bool IsConfigured => Settings.AiModel.Trim().Length > 0;

    public IChatProvider CreateProvider(AppSettings? settings = null)
    {
        settings ??= Settings;
        if (_factory is not null) return _factory(_http, settings);
        var preset = AiProviderPreset.Find(settings.AiProvider);
        var endpoint = string.IsNullOrWhiteSpace(settings.AiEndpoint) ? preset.Endpoint : settings.AiEndpoint.Trim();
        var key = SecretProtector.Unprotect(settings.AiApiKey);
        return preset.Name == "Anthropic"
            ? new AnthropicProvider(_http, endpoint, settings.AiModel, key)
            : new OpenAiCompatibleProvider(_http, endpoint, settings.AiModel, key);
    }

    /// <summary>Comprueba la conexión y lista los modelos (sirve para el selector de Configuración).</summary>
    public async Task<AiStatus> CheckAsync(AppSettings? settings = null, CancellationToken cancellationToken = default)
    {
        settings ??= Settings;
        try
        {
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            timeout.CancelAfter(TimeSpan.FromSeconds(8));
            var models = await CreateProvider(settings).ListModelsAsync(timeout.Token).ConfigureAwait(false);
            if (models.Count == 0) return new AiStatus(false, "El servidor responde, pero no tiene ningún modelo instalado.", models);
            if (settings.AiModel.Trim().Length == 0) return new AiStatus(false, "Elija un modelo en Configuración > Asistente de IA.", models);
            return new AiStatus(true, $"{AiProviderPreset.Find(settings.AiProvider).Name} · {settings.AiModel}", models);
        }
        catch (AiUnavailableException ex)
        {
            return new AiStatus(false, ex.Message, Array.Empty<string>());
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            return new AiStatus(false, "El servidor de modelos no responde.", Array.Empty<string>());
        }
    }

    private void EnsureConfigured()
    {
        if (!IsConfigured)
            throw new AiUnavailableException("No hay ningún modelo de IA configurado. Elija uno en Configuración > Asistente de IA " +
                                             "(por ejemplo, instale Ollama y descargue un modelo). Todo lo demás sigue funcionando sin IA.");
    }

    /// <summary>Respuesta en fragmentos, a medida que el modelo la genera.</summary>
    public async IAsyncEnumerable<string> StreamAsync(ChatRequest request, [System.Runtime.CompilerServices.EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        EnsureConfigured();
        await foreach (var chunk in CreateProvider().StreamAsync(request, cancellationToken).ConfigureAwait(false))
            yield return chunk;
    }

    public async Task<string> CompleteAsync(ChatRequest request, CancellationToken cancellationToken = default)
    {
        var sb = new StringBuilder();
        await foreach (var chunk in StreamAsync(request, cancellationToken).ConfigureAwait(false)) sb.Append(chunk);
        return sb.ToString().Trim();
    }
}
