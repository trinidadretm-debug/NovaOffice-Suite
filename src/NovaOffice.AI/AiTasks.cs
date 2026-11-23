using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using NovaOffice.Core.Modules;

namespace NovaOffice.AI;

public enum WritingAction { Draft, Continue, Summarize, Expand, Formal, Friendly, Persuasive, Outline }

/// <summary>
/// Tareas del asistente: construyen las instrucciones para el modelo y convierten su respuesta en datos
/// útiles (correcciones, traducciones, diapositivas, fórmulas). Los modelos locales pequeños no siempre
/// devuelven JSON perfecto, por eso el análisis es tolerante y hay alternativas fragmento a fragmento.
/// </summary>
public sealed class AiTasks
{
    public const string SystemPrompt =
        "Eres el asistente de redacción de NovaOffice Suite, una suite ofimática. " +
        "Respondes en el mismo idioma del texto que te dan (en español si no hay texto). " +
        "Devuelves sólo el resultado pedido: sin saludos, sin explicaciones sobre lo que haces, sin comillas alrededor " +
        "y sin formato Markdown (ni asteriscos ni almohadillas), salvo que se pida otra cosa.";

    public static readonly IReadOnlyList<string> Languages = new[]
    {
        "Español", "Inglés", "Francés", "Portugués", "Italiano", "Alemán", "Criollo haitiano", "Chino simplificado", "Japonés", "Árabe", "Ruso",
    };

    private readonly AiService _ai;

    public AiTasks(AiService ai) => _ai = ai;

    public AiService Service => _ai;

    private static ChatRequest Request(string user, double temperature = 0.4, int maxTokens = 2048) =>
        new(new[] { ChatMessage.System(SystemPrompt), ChatMessage.User(user) }, temperature, maxTokens);

    // ───────────────────────────── Redactar ─────────────────────────────

    public static ChatRequest Writing(WritingAction action, string text, string instruction, string documentContext)
    {
        var context = documentContext.Trim().Length > 0 && action is WritingAction.Draft or WritingAction.Outline
            ? $"\n\nContexto (documento actual, puede estar recortado):\n{documentContext}" : "";
        var extra = instruction.Trim().Length > 0 && action != WritingAction.Draft && action != WritingAction.Outline ? $"\nIndicaciones adicionales: {instruction.Trim()}" : "";
        var prompt = action switch
        {
            WritingAction.Draft => $"Escribe un borrador bien estructurado (párrafos, sin títulos en Markdown) según esta petición:\n{instruction}{context}",
            WritingAction.Continue => $"Continúa el siguiente texto con uno o dos párrafos coherentes, en el mismo estilo y tono. Devuelve sólo la continuación.{extra}\n\nTexto:\n{text}",
            WritingAction.Summarize => $"Resume el siguiente texto en un párrafo breve con sus ideas principales.{extra}\n\nTexto:\n{text}",
            WritingAction.Expand => $"Amplía el siguiente texto con más detalle y ejemplos, conservando su sentido y estilo.{extra}\n\nTexto:\n{text}",
            WritingAction.Formal => $"Reescribe el siguiente texto con un tono formal y profesional, conservando el significado.{extra}\n\nTexto:\n{text}",
            WritingAction.Friendly => $"Reescribe el siguiente texto con un tono cercano y amigable, conservando el significado.{extra}\n\nTexto:\n{text}",
            WritingAction.Persuasive => $"Reescribe el siguiente texto con un tono persuasivo y convincente, conservando el significado.{extra}\n\nTexto:\n{text}",
            _ => $"Crea un esquema con títulos y subtítulos (una línea por elemento; los subtítulos empiezan con «- ») según esta petición:\n{instruction}{(text.Trim().Length > 0 ? "\n\nTexto de partida:\n" + text : "")}{context}",
        };
        return Request(prompt, action is WritingAction.Draft or WritingAction.Expand or WritingAction.Continue ? 0.7 : 0.4);
    }

    /// <summary>Limpia restos de Markdown y comillas que los modelos añaden a veces.</summary>
    public static string CleanOutput(string text)
    {
        var t = text.Trim();
        t = Regex.Replace(t, @"^```[a-zA-Z]*\s*|\s*```$", "");
        t = Regex.Replace(t, @"^\s*#{1,6}\s+", "", RegexOptions.Multiline);
        t = Regex.Replace(t, @"\*\*(.+?)\*\*", "$1");
        if (t.Length > 1 && (t[0] == '"' && t[^1] == '"' || t[0] == '«' && t[^1] == '»')) t = t[1..^1];
        // Comilla suelta al principio o al final (respuesta cortada o mal cerrada).
        if (t.Count(c => c == '"') == 1) t = t.Trim('"');
        return t.Trim();
    }

    // ───────────────────────────── Corregir ─────────────────────────────

    public static ChatRequest Proofread(string text) => Request(
        "Revisa la ortografía, la gramática, la puntuación, el estilo y la claridad del texto. " +
        "Devuelve SÓLO un arreglo JSON; cada elemento es un objeto con: \"original\" (fragmento exacto, copiado letra por letra del texto, " +
        "lo más corto posible pero que aparezca una sola vez), \"corregido\" (el fragmento corregido) y \"motivo\" (explicación breve en español). " +
        "Si no hay nada que corregir, devuelve []. No incluyas cambios de preferencia personal.\n\nTexto:\n" + text, 0.1, 3000);

    public async Task<IReadOnlyList<TextCorrection>> ProofreadAsync(string text, CancellationToken cancellationToken)
    {
        var all = new List<TextCorrection>();
        foreach (var chunk in Chunks(text, 3500))
            all.AddRange(ParseCorrections(await _ai.CompleteAsync(Proofread(chunk), cancellationToken).ConfigureAwait(false), chunk));
        return all;
    }

    /// <summary>Correcciones válidas: el original existe en el texto y el cambio no es vacío.</summary>
    public static IReadOnlyList<TextCorrection> ParseCorrections(string response, string text)
    {
        var result = new List<TextCorrection>();
        if (Json.ExtractArray(response) is not { } array) return result;
        foreach (var item in array.OfType<JsonObject>())
        {
            var original = Json.Str(item, "original", "texto", "original_text");
            var replacement = Json.Str(item, "corregido", "correccion", "corrección", "replacement", "sugerencia");
            var reason = Json.Str(item, "motivo", "razon", "razón", "reason", "explicacion");
            if (original.Length == 0 || original == replacement || !text.Contains(original, StringComparison.Ordinal)) continue;
            if (result.Any(r => r.Original == original)) continue;
            result.Add(new TextCorrection(original, replacement, reason));
        }
        return result;
    }

    // ───────────────────────────── Traducir ─────────────────────────────

    public static ChatRequest TranslateBatch(IReadOnlyList<string> segments, string language) => Request(
        $"Traduce al {language.ToLowerInvariant()} cada elemento del siguiente arreglo JSON. " +
        "Conserva exactamente las etiquetas como <r0>, </r0>, <r1>, </r1> (traduce sólo el texto que contienen), los números, " +
        "los espacios iniciales y finales y los saltos de línea. Devuelve SÓLO un arreglo JSON de cadenas con el mismo número de elementos, en el mismo orden.\n\n" +
        JsonSerializer.Serialize(segments, Json.Options), 0.2, 4000);

    public static ChatRequest TranslateText(string text, string language) => Request(
        $"Traduce el siguiente texto al {language.ToLowerInvariant()}. Conserva los saltos de línea y las etiquetas como <r0>…</r0> si las hay. " +
        "Devuelve sólo la traducción.\n\nTexto:\n" + text, 0.2, 4000);

    /// <summary>
    /// Traduce fragmentos en lotes (pocas llamadas al modelo). Si un lote no vuelve como JSON con el mismo
    /// número de elementos, se traduce ese lote fragmento a fragmento.
    /// </summary>
    public async Task<IReadOnlyList<string>> TranslateSegmentsAsync(IReadOnlyList<string> segments, string language, IProgress<double>? progress, CancellationToken cancellationToken)
    {
        var result = new string[segments.Count];
        var batches = new List<List<int>>();
        var current = new List<int>();
        var size = 0;
        for (var i = 0; i < segments.Count; i++)
        {
            if (Segments.Strip(segments[i]).Trim().Length == 0 || !segments[i].Any(char.IsLetter))
            {
                result[i] = segments[i]; // vacío, números o símbolos: no se traduce
                continue;
            }
            if (current.Count > 0 && (size + segments[i].Length > 1800 || current.Count >= 25))
            {
                batches.Add(current);
                current = new List<int>();
                size = 0;
            }
            current.Add(i);
            size += segments[i].Length;
        }
        if (current.Count > 0) batches.Add(current);

        var done = 0;
        foreach (var batch in batches)
        {
            var source = batch.Select(i => segments[i]).ToList();
            IReadOnlyList<string>? translated = null;
            if (source.Count > 1)
            {
                var response = await _ai.CompleteAsync(TranslateBatch(source, language), cancellationToken).ConfigureAwait(false);
                if (Json.ExtractArray(response) is { } array && array.Count == source.Count && array.All(n => n is JsonValue))
                    translated = array.Select(n => n!.GetValue<string>()).ToList();
            }
            if (translated is null)
            {
                var list = new List<string>();
                foreach (var s in source) list.Add(CleanOutput(await _ai.CompleteAsync(TranslateText(s, language), cancellationToken).ConfigureAwait(false)));
                translated = list;
            }
            for (var k = 0; k < batch.Count; k++)
            {
                var original = segments[batch[k]];
                var text = translated[k];
                // Si el modelo perdió las marcas de formato, se reintenta ese fragmento solo (si vuelve a fallar,
                // el texto traducido se conserva en el primer tramo).
                if (original.Contains("<r1>", StringComparison.Ordinal) && !text.Contains("<r1>", StringComparison.Ordinal))
                {
                    var retry = CleanOutput(await _ai.CompleteAsync(TranslateText(original, language), cancellationToken).ConfigureAwait(false));
                    if (retry.Contains("<r1>", StringComparison.Ordinal)) text = retry;
                }
                result[batch[k]] = Segments.RestoreEdges(original, text);
            }
            done += batch.Count;
            progress?.Report(done / (double)Math.Max(1, batches.Sum(b => b.Count)));
        }
        return result;
    }

    // ───────────────────────────── NovaCalc ─────────────────────────────

    public static ChatRequest Formula(string description, string sheetDescription, string targetCell) => Request(
        "Escribe UNA fórmula de hoja de cálculo para NovaCalc (compatible con Excel; nombres de función en español como SUMA, SI, " +
        "BUSCARV, SUMAR.SI, CONTAR.SI, PROMEDIO, y separador de argumentos «;»). Usa las direcciones reales de las celdas de la hoja. " +
        $"La fórmula irá en la celda {targetCell}. Devuelve sólo la fórmula, empezando por «=».\n\n" +
        $"Petición: {description}\n\nHoja (columnas y primeras filas):\n{sheetDescription}", 0.1, 400);

    /// <summary>Saca la fórmula de la respuesta (aunque venga con explicaciones o entre comillas invertidas).</summary>
    public static string? ExtractFormula(string response)
    {
        var text = CleanOutput(response).Replace("`", "");
        var match = Regex.Match(text, @"=[^\r\n]+");
        return match.Success ? match.Value.Trim().TrimEnd('.', ' ') : null;
    }

    public static ChatRequest ExplainFormula(string formula, string cell) => Request(
        $"Explica en lenguaje sencillo, en pocas frases, qué calcula esta fórmula de la celda {cell} y cómo funciona cada parte:\n{formula}", 0.3, 800);

    public static ChatRequest AnalyzeData(string table, string question) => Request(
        "Analiza estos datos de una hoja de cálculo (tabla separada por tabuladores; la primera fila suele ser el encabezado). " +
        "Da los hallazgos más importantes (totales, tendencias, valores atípicos, comparaciones) en viñetas breves con «- »." +
        (question.Trim().Length > 0 ? $"\nPregunta concreta: {question}" : "") + $"\n\nDatos:\n{table}", 0.3, 1500);

    // ───────────────────────────── NovaSlides ─────────────────────────────

    public static ChatRequest PresentationOutline(string topic, int slides, string sourceText) => Request(
        $"Crea el contenido de una presentación de unas {slides} diapositivas sobre: {topic}.\n" +
        "Devuelve SÓLO un objeto JSON con la forma {\"diapositivas\":[{\"titulo\":\"…\",\"puntos\":[\"…\",\"…\"],\"notas\":\"…\"}]}. " +
        "La primera es la portada (puntos: un subtítulo). Cada diapositiva tiene de 3 a 5 puntos breves (máximo 12 palabras) y " +
        "notas del orador de 2 a 4 frases." + (sourceText.Trim().Length > 0 ? "\n\nBasa el contenido en este documento:\n" + sourceText : ""), 0.6, 4000);

    public static IReadOnlyList<OutlineSlide> ParseOutline(string response)
    {
        var slides = new List<OutlineSlide>();
        var root = Json.ExtractObject(response);
        var array = root?["diapositivas"] as JsonArray ?? root?["slides"] as JsonArray ?? Json.ExtractArray(response);
        if (array is not null)
        {
            foreach (var item in array.OfType<JsonObject>())
            {
                var title = Json.Str(item, "titulo", "título", "title");
                var bullets = (item["puntos"] ?? item["bullets"] ?? item["points"]) is JsonArray points
                    ? points.Select(p => p?.ToString().Trim() ?? "").Where(p => p.Length > 0).ToList() : new List<string>();
                var notes = Json.Str(item, "notas", "notes");
                if (title.Length > 0 || bullets.Count > 0) slides.Add(new OutlineSlide(title, bullets, notes));
            }
            return slides;
        }
        // Alternativa: esquema en texto (títulos y líneas con guion).
        OutlineSlide? current = null;
        var list = new List<string>();
        foreach (var raw in CleanOutput(response).Split('\n'))
        {
            var line = raw.Trim();
            if (line.Length == 0) continue;
            if (line.StartsWith('-') || line.StartsWith('•') || line.StartsWith('*'))
            {
                list.Add(line.TrimStart('-', '•', '*', ' '));
                continue;
            }
            if (current is not null) slides.Add(current with { Bullets = list.ToList() });
            current = new OutlineSlide(line.TrimEnd(':'), Array.Empty<string>(), "");
            list.Clear();
        }
        if (current is not null) slides.Add(current with { Bullets = list.ToList() });
        return slides;
    }

    public static ChatRequest SpeakerNotes(string slideText) => Request(
        "Redacta las notas del orador para esta diapositiva: lo que el presentador diría en voz alta, de forma natural, " +
        "en 80 a 150 palabras, sin repetir literalmente las viñetas.\n\nDiapositiva:\n" + slideText, 0.6, 600);

    // ───────────────────────────── Chat y preguntas sobre el documento ─────────────────────────────

    public const int MaxChatTurns = 12;

    public static ChatRequest Chat(IReadOnlyList<ChatMessage> history, string documentName, string documentText)
    {
        var messages = new List<ChatMessage>
        {
            ChatMessage.System(SystemPrompt.Replace("Devuelves sólo el resultado pedido: sin saludos, sin explicaciones sobre lo que haces, ", "Respondes de forma clara y breve, ")),
        };
        if (documentText.Trim().Length > 0)
            messages.Add(ChatMessage.System($"El usuario trabaja en «{documentName}». Contenido del documento (puede estar recortado):\n{documentText}\n" +
                                            "Cuando la pregunta trate del documento, responde basándote en ese contenido y di si algo no aparece en él."));
        // Sólo los últimos turnos: los modelos locales tienen un contexto corto y el documento ya ocupa buena parte.
        messages.AddRange(history.Skip(Math.Max(0, history.Count - MaxChatTurns)));
        return new ChatRequest(messages, 0.4, 2000);
    }

    // ───────────────────────────── Utilidades ─────────────────────────────

    /// <summary>Corta un texto largo en trozos por párrafos.</summary>
    public static IEnumerable<string> Chunks(string text, int size)
    {
        var sb = new StringBuilder();
        foreach (var paragraph in text.Replace("\r\n", "\n").Split('\n'))
        {
            if (sb.Length > 0 && sb.Length + paragraph.Length > size)
            {
                yield return sb.ToString();
                sb.Clear();
            }
            sb.Append(paragraph).Append('\n');
        }
        if (sb.ToString().Trim().Length > 0) yield return sb.ToString();
    }
}

/// <summary>Utilidades de fragmentos para traducir (las marcas se definen en <see cref="AssistantSegments"/>).</summary>
public static class Segments
{
    public static string Encode(IReadOnlyList<string> runs) => AssistantSegments.Encode(runs);
    public static IReadOnlyList<string> Decode(string translated, int runCount) => AssistantSegments.Decode(translated, runCount);
    public static string Strip(string text) => AssistantSegments.Strip(text);

    /// <summary>Conserva los espacios del principio y del final del original (los modelos los quitan).</summary>
    public static string RestoreEdges(string original, string translated)
    {
        var lead = original.Length - original.TrimStart().Length;
        var trail = original.Length - original.TrimEnd().Length;
        var core = translated.Trim();
        return original[..lead] + core + (trail > 0 ? original[^trail..] : "");
    }
}

/// <summary>Lectura tolerante de JSON escrito por un modelo (con texto alrededor, bloques ```json…).</summary>
public static class Json
{
    public static readonly JsonSerializerOptions Options = new() { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping };

    public static JsonArray? ExtractArray(string text) => Extract(text, '[', ']') as JsonArray;

    public static JsonObject? ExtractObject(string text) => Extract(text, '{', '}') as JsonObject;

    private static JsonNode? Extract(string text, char open, char close)
    {
        var cleaned = Regex.Replace(text, "```(json)?", "");
        for (var start = cleaned.IndexOf(open); start >= 0; start = cleaned.IndexOf(open, start + 1))
        {
            var depth = 0;
            var inString = false;
            for (var i = start; i < cleaned.Length; i++)
            {
                var c = cleaned[i];
                if (inString)
                {
                    if (c == '\\') i++;
                    else if (c == '"') inString = false;
                    continue;
                }
                if (c == '"') inString = true;
                else if (c == open) depth++;
                else if (c == close && --depth == 0)
                {
                    try
                    {
                        return JsonNode.Parse(cleaned[start..(i + 1)], documentOptions: new JsonDocumentOptions { AllowTrailingCommas = true });
                    }
                    catch (JsonException)
                    {
                        break;
                    }
                }
            }
        }
        return null;
    }

    public static string Str(JsonObject item, params string[] keys)
    {
        foreach (var key in keys)
            if (item.TryGetPropertyValue(key, out var value) && value is JsonValue v && v.TryGetValue<string>(out var s)) return s;
        return "";
    }
}
