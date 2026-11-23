using System.Collections.Concurrent;
using System.Text.Json.Nodes;
using NovaOffice.Proofing;

namespace NovaOffice.AI;

/// <summary>
/// Revisión gramatical con la IA mientras se escribe, sin bloquear: <see cref="Check"/> devuelve al
/// instante lo que ya se sabe del párrafo y, si aún no se revisó, lo pone en cola. Un único trabajo en
/// segundo plano envía los párrafos al modelo (de uno en uno, con pausa) y, al llegar la respuesta, pide
/// que se repinten los subrayados azules. Sólo funciona con proveedores locales: no se envía texto a
/// internet mientras se escribe.
/// </summary>
public sealed class AiGrammarChecker : IGrammarChecker, IDisposable
{
    private readonly AiService _ai;
    private readonly Func<bool> _enabled;
    private readonly Action<IReadOnlyList<string>> _updated;
    private readonly ConcurrentDictionary<string, IReadOnlyList<ProofingIssue>> _results = new(StringComparer.Ordinal);
    private readonly ConcurrentQueue<(string Text, ProofingLanguage Language)> _queue = new();
    private readonly ConcurrentDictionary<string, byte> _queued = new(StringComparer.Ordinal);
    private readonly SemaphoreSlim _signal = new(0);
    private readonly CancellationTokenSource _stop = new();
    private DateTime _pausedUntil = DateTime.MinValue;

    public AiGrammarChecker(AiService ai, Func<bool> enabled, Action<IReadOnlyList<string>> updated, bool startWorker = true)
    {
        _ai = ai;
        _enabled = enabled;
        _updated = updated;
        if (startWorker) _ = Task.Run(WorkerAsync);
    }

    /// <summary>Pausa entre peticiones: no satura un equipo modesto.</summary>
    public TimeSpan Delay { get; set; } = TimeSpan.FromSeconds(1.5);

    /// <summary>Espera antes de reintentar cuando el modelo no está disponible.</summary>
    public TimeSpan RetryAfter { get; set; } = TimeSpan.FromMinutes(2);

    public IReadOnlyList<ProofingIssue> Check(string paragraph, ProofingLanguage language)
    {
        if (_results.TryGetValue(paragraph, out var known)) return known;
        if (_enabled() && Worth(paragraph) && _queued.TryAdd(paragraph, 0))
        {
            _queue.Enqueue((paragraph, language));
            _signal.Release();
        }
        return Array.Empty<ProofingIssue>();
    }

    private static bool Worth(string paragraph) =>
        paragraph.Length is >= 25 and <= 2500 && paragraph.Count(c => c == ' ') >= 4;

    private async Task WorkerAsync()
    {
        while (!_stop.IsCancellationRequested)
        {
            try
            {
                await _signal.WaitAsync(_stop.Token).ConfigureAwait(false);
                await Task.Delay(Delay, _stop.Token).ConfigureAwait(false);
                if (DateTime.UtcNow < _pausedUntil || !_enabled())
                {
                    // En pausa o desactivado: se vacía la cola para que esos párrafos puedan volver a pedirse más tarde.
                    DropQueue();
                    continue;
                }
                // Se revisa el párrafo más reciente de la ráfaga (el que se está escribiendo); los anteriores
                // se descartan de la cola y se volverán a pedir cuando se repinte su párrafo.
                (string Text, ProofingLanguage Language)? newest = null;
                while (_queue.TryDequeue(out var queued))
                {
                    if (newest is { } previous) _queued.TryRemove(previous.Text, out _);
                    newest = queued;
                }
                if (newest is not { } item) continue;
                try
                {
                    await ProcessAsync(item.Text, item.Language, _stop.Token).ConfigureAwait(false);
                }
                finally
                {
                    _queued.TryRemove(item.Text, out _);
                }
            }
            catch (OperationCanceledException) when (_stop.IsCancellationRequested)
            {
                return;
            }
            catch (Exception ex) when (ex is AiUnavailableException or OperationCanceledException or HttpRequestException or IOException)
            {
                // Sin modelo, sin conexión o el modelo tardó demasiado: se reintenta más tarde sin molestar al usuario.
                // (Una cancelación que no viene del cierre de la aplicación es un tiempo de espera agotado.)
                _pausedUntil = DateTime.UtcNow + RetryAfter;
                DropQueue();
            }
            catch (Exception ex) when (ex is System.Text.Json.JsonException or InvalidOperationException or FormatException)
            {
                // Respuesta inesperada del modelo: se ignora ese párrafo y el trabajo sigue.
            }
        }
    }

    private void DropQueue()
    {
        while (_queue.TryDequeue(out var dropped)) _queued.TryRemove(dropped.Text, out _);
    }

    internal async Task ProcessAsync(string text, ProofingLanguage language, CancellationToken cancellationToken)
    {
        var response = await _ai.CompleteAsync(Prompt(text, language), cancellationToken).ConfigureAwait(false);
        var issues = Parse(response, text);
        _results[text] = issues;
        _queued.TryRemove(text, out _);
        if (_results.Count > 2000) _results.Clear();
        if (issues.Count > 0) _updated(new[] { text });
    }

    internal static ChatRequest Prompt(string text, ProofingLanguage language) => new(new[]
    {
        ChatMessage.System(AiTasks.SystemPrompt),
        ChatMessage.User(
            $"Busca SÓLO errores gramaticales claros (concordancia, tiempos verbales, preposiciones, palabras que faltan o sobran) en este párrafo en {(language.IsSpanish ? "español" : "inglés")}. " +
            "No señales estilo ni preferencias. Devuelve SÓLO un arreglo JSON de objetos con \"texto\" (fragmento exacto del párrafo, copiado letra por letra), " +
            "\"sugerencia\" (cómo debería decir) y \"motivo\" (explicación muy breve en español). Si no hay errores, devuelve [].\n\nPárrafo:\n" + text),
    }, 0.0, 600);

    internal static IReadOnlyList<ProofingIssue> Parse(string response, string text)
    {
        var issues = new List<ProofingIssue>();
        if (Json.ExtractArray(response) is not { } array) return issues;
        foreach (var item in array.OfType<JsonObject>())
        {
            var fragment = Json.Str(item, "texto", "original", "text");
            var suggestion = Json.Str(item, "sugerencia", "corregido", "suggestion");
            var reason = Json.Str(item, "motivo", "reason");
            if (fragment.Length == 0 || fragment == suggestion) continue;
            var start = text.IndexOf(fragment, StringComparison.Ordinal);
            if (start < 0) continue;
            issues.Add(new ProofingIssue(start, fragment.Length, ProofingIssueKind.Grammar, fragment,
                "IA: " + (reason.Length > 0 ? reason : "posible error gramatical."), suggestion.Length > 0 ? new[] { suggestion } : Array.Empty<string>()));
        }
        return issues;
    }

    public void Dispose()
    {
        _stop.Cancel();
        _signal.Dispose();
    }
}
