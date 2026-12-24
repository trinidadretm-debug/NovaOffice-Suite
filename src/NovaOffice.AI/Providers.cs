using System.Net;
using System.Net.Http.Headers;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace NovaOffice.AI;

public sealed record ChatMessage(string Role, string Content)
{
    public static ChatMessage System(string text) => new("system", text);
    public static ChatMessage User(string text) => new("user", text);
    public static ChatMessage Assistant(string text) => new("assistant", text);
}

public sealed record ChatRequest(IReadOnlyList<ChatMessage> Messages, double Temperature = 0.4, int MaxTokens = 2048);

/// <summary>Error con un mensaje claro para el usuario (sin modelo, sin conexión, clave incorrecta…).</summary>
public sealed class AiUnavailableException(string message, Exception? inner = null) : Exception(message, inner);

/// <summary>Un proveedor de modelos de lenguaje.</summary>
public interface IChatProvider
{
    IAsyncEnumerable<string> StreamAsync(ChatRequest request, CancellationToken cancellationToken);
    Task<IReadOnlyList<string>> ListModelsAsync(CancellationToken cancellationToken);
}

/// <summary>
/// API compatible con OpenAI (/chat/completions): Ollama, LM Studio, OpenAI, OpenRouter y otros.
/// </summary>
public sealed class OpenAiCompatibleProvider(HttpClient http, string endpoint, string model, string apiKey) : IChatProvider
{
    private string Url(string path) => endpoint.TrimEnd('/') + path;

    private HttpRequestMessage Message(HttpMethod method, string path, JsonNode? body = null)
    {
        var message = new HttpRequestMessage(method, Url(path));
        if (apiKey.Length > 0) message.Headers.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
        if (endpoint.Contains("openrouter.ai", StringComparison.OrdinalIgnoreCase))
        {
            message.Headers.Add("X-Title", "NovaOffice Suite");
        }
        if (body is not null) message.Content = new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json");
        return message;
    }

    public async IAsyncEnumerable<string> StreamAsync(ChatRequest request, [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        var body = new JsonObject
        {
            ["model"] = model,
            ["stream"] = true,
            ["temperature"] = request.Temperature,
            ["max_tokens"] = request.MaxTokens,
            ["messages"] = new JsonArray(request.Messages.Select(m => (JsonNode)new JsonObject { ["role"] = m.Role, ["content"] = m.Content }).ToArray()),
        };
        using var response = await SendAdapting(body, cancellationToken).ConfigureAwait(false);
        await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken).ConfigureAwait(false);
        using var reader = new StreamReader(stream, Encoding.UTF8);
        var filter = new ThinkFilter();
        while (await reader.ReadLineAsync(cancellationToken).ConfigureAwait(false) is { } line)
        {
            if (!line.StartsWith("data:", StringComparison.Ordinal)) continue;
            var data = line[5..].Trim();
            if (data == "[DONE]") break;
            string? text = null;
            try
            {
                var node = JsonNode.Parse(data);
                if (node?["error"] is { } error) throw new AiUnavailableException("El proveedor devolvió un error: " + (error["message"]?.ToString() ?? error.ToString()));
                text = node?["choices"]?[0]?["delta"]?["content"]?.GetValue<string>()
                       ?? node?["choices"]?[0]?["message"]?["content"]?.GetValue<string>();
            }
            catch (JsonException)
            {
                continue;
            }
            if (string.IsNullOrEmpty(text)) continue;
            var visible = filter.Push(text);
            if (visible.Length > 0) yield return visible;
        }
        var rest = filter.Flush();
        if (rest.Length > 0) yield return rest;
    }

    public async Task<IReadOnlyList<string>> ListModelsAsync(CancellationToken cancellationToken)
    {
        using var message = Message(HttpMethod.Get, "/models");
        using var response = await Send(message, cancellationToken).ConfigureAwait(false);
        var node = JsonNode.Parse(await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false));
        return (node?["data"] as JsonArray ?? new JsonArray())
            .Select(m => m?["id"]?.GetValue<string>() ?? "")
            .Where(id => id.Length > 0 && !id.Contains("embed", StringComparison.OrdinalIgnoreCase))
            .OrderBy(id => id, StringComparer.OrdinalIgnoreCase).ToList();
    }

    /// <summary>Algunos modelos recientes rechazan parámetros clásicos: se quitan o cambian y se reintenta.</summary>
    private async Task<HttpResponseMessage> SendAdapting(JsonObject body, CancellationToken cancellationToken)
    {
        while (true)
        {
            using var message = Message(HttpMethod.Post, "/chat/completions", body);
            try
            {
                return await Send(message, cancellationToken).ConfigureAwait(false);
            }
            catch (AiUnavailableException ex) when (Errors.Adapt(body, ex))
            {
            }
        }
    }

    private async Task<HttpResponseMessage> Send(HttpRequestMessage message, CancellationToken cancellationToken)
    {
        HttpResponseMessage response;
        try
        {
            response = await http.SendAsync(message, HttpCompletionOption.ResponseHeadersRead, cancellationToken).ConfigureAwait(false);
        }
        catch (HttpRequestException ex)
        {
            throw new AiUnavailableException($"No se pudo conectar con {endpoint}. Compruebe que el servidor de modelos (Ollama o LM Studio) está abierto.", ex);
        }
        catch (TaskCanceledException ex) when (!cancellationToken.IsCancellationRequested)
        {
            throw new AiUnavailableException("El modelo tardó demasiado en responder.", ex);
        }
        if (response.IsSuccessStatusCode) return response;
        var detail = await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
        response.Dispose();
        throw Errors.FromStatus(response.StatusCode, detail);
    }
}

/// <summary>API de mensajes de Anthropic (Claude).</summary>
public sealed class AnthropicProvider(HttpClient http, string endpoint, string model, string apiKey) : IChatProvider
{
    private HttpRequestMessage Message(HttpMethod method, string path, JsonNode? body = null)
    {
        var message = new HttpRequestMessage(method, endpoint.TrimEnd('/') + path);
        message.Headers.Add("x-api-key", apiKey);
        message.Headers.Add("anthropic-version", "2023-06-01");
        if (body is not null) message.Content = new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json");
        return message;
    }

    public async IAsyncEnumerable<string> StreamAsync(ChatRequest request, [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        if (apiKey.Length == 0) throw new AiUnavailableException("Falta la clave de API de Anthropic (Configuración > Asistente de IA).");
        var system = string.Join("\n\n", request.Messages.Where(m => m.Role == "system").Select(m => m.Content));
        var body = new JsonObject
        {
            ["model"] = model,
            ["max_tokens"] = request.MaxTokens,
            ["stream"] = true,
            ["temperature"] = request.Temperature,
            ["messages"] = new JsonArray(request.Messages.Where(m => m.Role != "system")
                .Select(m => (JsonNode)new JsonObject { ["role"] = m.Role, ["content"] = m.Content }).ToArray()),
        };
        if (system.Length > 0) body["system"] = system;
        HttpResponseMessage response;
        while (true)
        {
            using var message = Message(HttpMethod.Post, "/messages", body);
            try
            {
                response = await http.SendAsync(message, HttpCompletionOption.ResponseHeadersRead, cancellationToken).ConfigureAwait(false);
            }
            catch (HttpRequestException ex)
            {
                throw new AiUnavailableException("No se pudo conectar con Anthropic. Compruebe la conexión a internet.", ex);
            }
            catch (TaskCanceledException ex) when (!cancellationToken.IsCancellationRequested)
            {
                throw new AiUnavailableException("El modelo tardó demasiado en responder.", ex);
            }
            if (response.IsSuccessStatusCode) break;
            var error = Errors.FromStatus(response.StatusCode, await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false));
            response.Dispose();
            if (!Errors.Adapt(body, error)) throw error;
        }
        using (response)
        {
            await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken).ConfigureAwait(false);
            using var reader = new StreamReader(stream, Encoding.UTF8);
            while (await reader.ReadLineAsync(cancellationToken).ConfigureAwait(false) is { } line)
            {
                if (!line.StartsWith("data:", StringComparison.Ordinal)) continue;
                JsonNode? node;
                try { node = JsonNode.Parse(line[5..].Trim()); }
                catch (JsonException) { continue; }
                var type = node?["type"]?.GetValue<string>();
                if (type == "error") throw new AiUnavailableException("Anthropic devolvió un error: " + node?["error"]?["message"]);
                if (type == "message_stop") break;
                if (type == "content_block_delta" && node?["delta"]?["text"]?.GetValue<string>() is { Length: > 0 } text) yield return text;
            }
        }
    }

    public async Task<IReadOnlyList<string>> ListModelsAsync(CancellationToken cancellationToken)
    {
        if (apiKey.Length == 0) throw new AiUnavailableException("Falta la clave de API de Anthropic.");
        using var message = Message(HttpMethod.Get, "/models?limit=100");
        HttpResponseMessage response;
        try
        {
            response = await http.SendAsync(message, cancellationToken).ConfigureAwait(false);
        }
        catch (HttpRequestException ex)
        {
            throw new AiUnavailableException("No se pudo conectar con Anthropic. Compruebe la conexión a internet.", ex);
        }
        using (response)
        {
            var text = await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode) throw Errors.FromStatus(response.StatusCode, text);
            return (JsonNode.Parse(text)?["data"] as JsonArray ?? new JsonArray())
                .Select(m => m?["id"]?.GetValue<string>() ?? "").Where(id => id.Length > 0).ToList();
        }
    }
}

internal static class Errors
{
    /// <summary>
    /// Si el proveedor rechazó un parámetro opcional, corrige la petición y devuelve true para reintentar.
    /// Cada ajuste sólo puede hacerse una vez, así que nunca se repite sin fin.
    /// </summary>
    public static bool Adapt(JsonObject body, AiUnavailableException error)
    {
        if (!error.Message.Contains("(400)", StringComparison.Ordinal)) return false;
        if (error.Message.Contains("max_completion_tokens", StringComparison.Ordinal) && body["max_tokens"] is { } max)
        {
            var value = max.GetValue<int>();
            body.Remove("max_tokens");
            body["max_completion_tokens"] = value;
            return true;
        }
        return error.Message.Contains("temperature", StringComparison.OrdinalIgnoreCase) && body.Remove("temperature");
    }

    public static AiUnavailableException FromStatus(HttpStatusCode status, string detail)
    {
        string? message = null;
        try
        {
            var node = JsonNode.Parse(detail);
            message = node?["error"]?["message"]?.ToString() ?? node?["error"]?.ToString() ?? node?["message"]?.ToString();
        }
        catch (JsonException)
        {
            message = detail.Length > 200 ? detail[..200] : detail;
        }
        return status switch
        {
            HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden => new AiUnavailableException("La clave de API no es válida o no tiene permiso para ese modelo."),
            HttpStatusCode.NotFound => new AiUnavailableException("El modelo o la dirección del servidor no existe. Revise el modelo elegido en Configuración." + (message is { Length: > 0 } ? $"\n({message})" : "")),
            HttpStatusCode.TooManyRequests => new AiUnavailableException("El proveedor limitó las solicitudes. Espere un momento y vuelva a intentarlo."),
            _ => new AiUnavailableException($"El proveedor respondió con un error ({(int)status}). {message}"),
        };
    }
}

/// <summary>Quita el razonamiento interno (&lt;think&gt;…&lt;/think&gt;) de los modelos que lo muestran, aunque llegue partido.</summary>
public sealed class ThinkFilter
{
    private readonly StringBuilder _pending = new();
    private bool _inside;
    private const string Open = "<think>", Close = "</think>";

    public string Push(string chunk)
    {
        _pending.Append(chunk);
        var output = new StringBuilder();
        while (true)
        {
            var text = _pending.ToString();
            var tag = _inside ? Close : Open;
            var index = text.IndexOf(tag, StringComparison.Ordinal);
            if (index >= 0)
            {
                if (!_inside) output.Append(text[..index]);
                _pending.Remove(0, index + tag.Length);
                _inside = !_inside;
                continue;
            }
            // Se guarda un posible comienzo de etiqueta partida entre fragmentos.
            var keep = 0;
            for (var k = Math.Min(tag.Length - 1, text.Length); k > 0; k--)
                if (tag.StartsWith(text[^k..], StringComparison.Ordinal)) { keep = k; break; }
            if (!_inside) output.Append(text[..^keep]);
            _pending.Remove(0, text.Length - keep);
            break;
        }
        return output.ToString();
    }

    public string Flush()
    {
        var rest = _inside ? "" : _pending.ToString();
        _pending.Clear();
        return rest;
    }
}
