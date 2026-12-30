using System.Net;
using System.Net.Http;
using System.Runtime.CompilerServices;
using System.Text;
using NovaOffice.Core.Data;
using NovaOffice.Core.Modules;
using NovaOffice.Proofing;

namespace NovaOffice.AI.Tests;

/// <summary>Proveedor simulado: responde con una función y entrega el texto en trozos pequeños, como un modelo real.</summary>
internal sealed class FakeProvider(Func<ChatRequest, string> respond) : IChatProvider
{
    public List<ChatRequest> Requests { get; } = new();

    public async IAsyncEnumerable<string> StreamAsync(ChatRequest request, [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        Requests.Add(request);
        var text = respond(request);
        for (var i = 0; i < text.Length; i += 5)
        {
            cancellationToken.ThrowIfCancellationRequested();
            await Task.Yield();
            yield return text.Substring(i, Math.Min(5, text.Length - i));
        }
    }

    public Task<IReadOnlyList<string>> ListModelsAsync(CancellationToken cancellationToken) =>
        Task.FromResult<IReadOnlyList<string>>(new[] { "modelo-de-prueba" });
}

/// <summary>Responde a peticiones HTTP con un texto fijo (para probar el formato de cada API).</summary>
internal sealed class StubHandler(HttpStatusCode status, string body) : HttpMessageHandler
{
    public HttpRequestMessage? Last { get; private set; }
    public string? LastBody { get; private set; }

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        Last = request;
        LastBody = request.Content is null ? null : await request.Content.ReadAsStringAsync(cancellationToken);
        return new HttpResponseMessage(status) { Content = new StringContent(body, Encoding.UTF8) };
    }
}

internal static class Ai
{
    public static (AiService Service, FakeProvider Fake) Create(Func<ChatRequest, string> respond, string model = "modelo-de-prueba", string provider = "Ollama")
    {
        var fake = new FakeProvider(respond);
        var settings = new AppSettings { AiModel = model, AiProvider = provider };
        return (new AiService(() => settings, new HttpClient(), (_, _) => fake), fake);
    }

    public static string LastUser(ChatRequest r) => r.Messages.Last(m => m.Role == "user").Content;
}

public class ProviderTests
{
    [Fact]
    public async Task OpenAI_compatible_lee_el_flujo_y_quita_el_razonamiento()
    {
        var sse = string.Join("\n", new[]
        {
            "data: {\"choices\":[{\"delta\":{\"content\":\"<thi\"}}]}",
            "data: {\"choices\":[{\"delta\":{\"content\":\"nk>pensando…</th\"}}]}",
            "data: {\"choices\":[{\"delta\":{\"content\":\"ink>Hola, \"}}]}",
            "",
            "data: {\"choices\":[{\"delta\":{\"content\":\"¿qué tal?\"}}]}",
            "data: [DONE]",
        });
        var handler = new StubHandler(HttpStatusCode.OK, sse);
        var provider = new OpenAiCompatibleProvider(new HttpClient(handler), "http://localhost:1234/v1", "mistral", "");
        var sb = new StringBuilder();
        await foreach (var chunk in provider.StreamAsync(new ChatRequest(new[] { ChatMessage.User("hola") }), CancellationToken.None)) sb.Append(chunk);
        Assert.Equal("Hola, ¿qué tal?", sb.ToString());
        Assert.Equal("http://localhost:1234/v1/chat/completions", handler.Last!.RequestUri!.ToString());
        Assert.Contains("\"stream\":true", handler.LastBody);
        Assert.Contains("\"model\":\"mistral\"", handler.LastBody);
        Assert.Null(handler.Last.Headers.Authorization); // local: sin clave
    }

    [Fact]
    public async Task Anthropic_usa_su_formato_de_mensajes()
    {
        var sse = string.Join("\n", new[]
        {
            "event: message_start", "data: {\"type\":\"message_start\"}",
            "event: content_block_delta", "data: {\"type\":\"content_block_delta\",\"delta\":{\"type\":\"text_delta\",\"text\":\"Buenos \"}}",
            "event: content_block_delta", "data: {\"type\":\"content_block_delta\",\"delta\":{\"type\":\"text_delta\",\"text\":\"días\"}}",
            "event: message_stop", "data: {\"type\":\"message_stop\"}",
        });
        var handler = new StubHandler(HttpStatusCode.OK, sse);
        var provider = new AnthropicProvider(new HttpClient(handler), "https://api.anthropic.com/v1", "claude-sonnet-5-5", "clave");
        var sb = new StringBuilder();
        await foreach (var chunk in provider.StreamAsync(new ChatRequest(new[] { ChatMessage.System("sistema"), ChatMessage.User("hola") }), CancellationToken.None)) sb.Append(chunk);
        Assert.Equal("Buenos días", sb.ToString());
        Assert.Equal("clave", handler.Last!.Headers.GetValues("x-api-key").Single());
        Assert.Contains("\"system\":\"sistema\"", handler.LastBody);
        Assert.DoesNotContain("\"role\":\"system\"", handler.LastBody);
    }

    [Fact]
    public async Task Errores_se_explican_al_usuario()
    {
        var unauthorized = new OpenAiCompatibleProvider(new HttpClient(new StubHandler(HttpStatusCode.Unauthorized, "{\"error\":{\"message\":\"bad key\"}}")), "https://api.openai.com/v1", "gpt", "x");
        var ex = await Assert.ThrowsAsync<AiUnavailableException>(async () =>
        {
            await foreach (var _ in unauthorized.StreamAsync(new ChatRequest(new[] { ChatMessage.User("a") }), CancellationToken.None)) { }
        });
        Assert.Contains("clave de API", ex.Message);

        // Servidor apagado (puerto cerrado): aviso claro, sin excepción técnica.
        var offline = new AiService(() => new AppSettings { AiProvider = "Ollama", AiEndpoint = "http://127.0.0.1:9", AiModel = "llama" });
        var status = await offline.CheckAsync();
        Assert.False(status.Available);
        Assert.Contains("Ollama", status.Message);

        var unconfigured = new AiService(() => new AppSettings { AiModel = "" });
        var ex2 = await Assert.ThrowsAsync<AiUnavailableException>(() => unconfigured.CompleteAsync(new ChatRequest(new[] { ChatMessage.User("a") })));
        Assert.Contains("Configuración", ex2.Message);
    }

    [Fact]
    public void Filtro_de_razonamiento_funciona_con_etiquetas_partidas()
    {
        var filter = new ThinkFilter();
        var output = string.Concat(new[] { "Antes <", "thi", "nk>oculto</", "think> después <", "b>negrita" }.Select(filter.Push)) + filter.Flush();
        Assert.Equal("Antes  después <b>negrita", output);
    }

    [Fact]
    public void Clave_de_api_se_guarda_cifrada()
    {
        var stored = SecretProtector.Protect("sk-secreta-123");
        Assert.StartsWith("dpapi:", stored);
        Assert.DoesNotContain("secreta", stored);
        Assert.Equal("sk-secreta-123", SecretProtector.Unprotect(stored));
        Assert.Equal("", SecretProtector.Unprotect("dpapi:basura"));
    }
}

public class TaskTests
{
    [Fact]
    public void Json_tolerante_con_texto_alrededor_y_bloques_de_codigo()
    {
        var response = "Claro, aquí tienes:\n```json\n[{\"original\": \"herror\", \"corregido\": \"error\", \"motivo\": \"ortografía\"},\n {\"original\": \"no existe\", \"corregido\": \"x\", \"motivo\": \"\"},]\n```\nEspero que ayude.";
        var corrections = AiTasks.ParseCorrections(response, "Esto es un herror de prueba.");
        var c = Assert.Single(corrections); // el que no aparece en el texto se descarta
        Assert.Equal(("herror", "error", "ortografía"), (c.Original, c.Replacement, c.Reason));
    }

    [Fact]
    public void Esquema_de_presentacion_en_json_o_en_texto()
    {
        var json = "{\"diapositivas\":[{\"titulo\":\"Energía solar\",\"puntos\":[\"Ahorro\"],\"notas\":\"Bienvenida\"},{\"titulo\":\"Costos\",\"puntos\":[\"Paneles\",\"Instalación\"],\"notas\":\"\"}]}";
        var slides = AiTasks.ParseOutline(json);
        Assert.Equal(2, slides.Count);
        Assert.Equal("Costos", slides[1].Title);
        Assert.Equal(new[] { "Paneles", "Instalación" }, slides[1].Bullets);
        var text = AiTasks.ParseOutline("Introducción\n- Contexto\n- Objetivos\nResultados:\n- Datos");
        Assert.Equal(new[] { "Introducción", "Resultados" }, text.Select(s => s.Title));
        Assert.Equal(2, text[0].Bullets.Count);
    }

    [Fact]
    public void Formula_se_extrae_de_la_respuesta()
    {
        Assert.Equal("=SUMA(B2:B13)", AiTasks.ExtractFormula("La fórmula es:\n`=SUMA(B2:B13)`."));
        Assert.Equal("=SUMAR.SI(A2:A20;\"Noviembre\";B2:B20)", AiTasks.ExtractFormula("```\n=SUMAR.SI(A2:A20;\"Noviembre\";B2:B20)\n```"));
        Assert.Null(AiTasks.ExtractFormula("No sé hacerlo"));
    }

    [Fact]
    public void Marcas_de_formato_ida_y_vuelta()
    {
        var encoded = Segments.Encode(new[] { "Hola ", "mundo", " feliz" });
        Assert.Equal("<r0>Hola </r0><r1>mundo</r1><r2> feliz</r2>", encoded);
        Assert.Equal(new[] { "Hello ", "world", " happy" }, Segments.Decode("<r0>Hello </r0><r1>world</r1><r2> happy</r2>", 3));
        // Si el modelo pierde las marcas, el texto completo va al primer tramo (nunca se pierde texto).
        Assert.Equal(new[] { "Hello world happy", "", "" }, Segments.Decode("Hello world happy", 3));
        Assert.Equal("  Hello\n", Segments.RestoreEdges("  Hola\n", "Hello"));
    }

    [Fact]
    public async Task Traduccion_por_lotes_y_alternativa_fragmento_a_fragmento()
    {
        var batchCalls = 0;
        var (service, fake) = Ai.Create(r =>
        {
            var user = Ai.LastUser(r);
            if (user.Contains("arreglo JSON"))
            {
                batchCalls++;
                // Primer lote: JSON roto → se traduce fragmento a fragmento.
                if (batchCalls == 1) return "[\"no es json válido";
                return "[\"<r0>Good </r0><r1>morning</r1>\", \"Bye\"]";
            }
            var text = user[(user.LastIndexOf("Texto:\n", StringComparison.Ordinal) + 7)..];
            return "EN:" + text;
        });
        var tasks = new AiTasks(service);
        var segments = new[] { "<r0>Buenos </r0><r1>días</r1>", "Adiós", "123", "  " };
        var first = await tasks.TranslateSegmentsAsync(segments, "Inglés", null, CancellationToken.None);
        Assert.Equal("EN:<r0>Buenos </r0><r1>días</r1>", first[0]);
        Assert.Equal("EN:Adiós", first[1]);
        Assert.Equal("123", first[2]);   // sin letras: no se envía
        Assert.Equal("  ", first[3]);
        var second = await tasks.TranslateSegmentsAsync(segments, "Inglés", null, CancellationToken.None);
        Assert.Equal(new[] { "<r0>Good </r0><r1>morning</r1>", "Bye", "123", "  " }, second);
    }

    [Fact]
    public async Task Gramatica_con_ia_no_bloquea_y_avisa_al_llegar()
    {
        var (service, _) = Ai.Create(_ => "[{\"texto\": \"los casa\", \"sugerencia\": \"las casas\", \"motivo\": \"concordancia\"}]");
        var updated = new List<string>();
        using var checker = new AiGrammarChecker(service, () => true, p => updated.AddRange(p), startWorker: false);
        var paragraph = "Ayer visitamos los casa del pueblo con toda la familia.";
        var language = ProofingLanguage.All[0];
        Assert.Empty(checker.Check(paragraph, language)); // al instante: nada (queda en cola)
        await checker.ProcessAsync(paragraph, language, CancellationToken.None);
        var issue = Assert.Single(checker.Check(paragraph, language));
        Assert.Equal(paragraph.IndexOf("los casa", StringComparison.Ordinal), issue.Start);
        Assert.Equal(ProofingIssueKind.Grammar, issue.Kind);
        Assert.Equal("las casas", issue.Suggestions[0]);
        Assert.Equal(new[] { paragraph }, updated);
    }

    [Fact]
    public async Task Gramatica_sigue_funcionando_tras_un_tiempo_de_espera_agotado()
    {
        var calls = 0;
        var (service, _) = Ai.Create(_ =>
        {
            // La primera petición agota el tiempo de espera (cancelación que no viene del cierre de la aplicación).
            if (Interlocked.Increment(ref calls) == 1) throw new TaskCanceledException("tiempo agotado");
            return "[{\"texto\": \"los casa\", \"sugerencia\": \"las casas\", \"motivo\": \"concordancia\"}]";
        });
        var updated = new List<string>();
        using var checker = new AiGrammarChecker(service, () => true, p => { lock (updated) updated.AddRange(p); })
        {
            Delay = TimeSpan.FromMilliseconds(10),
            RetryAfter = TimeSpan.FromMilliseconds(50),
        };
        var language = ProofingLanguage.All[0];
        var paragraph = "Ayer visitamos los casa del pueblo con toda la familia.";
        checker.Check(paragraph, language);                 // falla por tiempo agotado
        await Task.Delay(300);
        Assert.Empty(checker.Check(paragraph, language));   // la cola se vació: se vuelve a pedir
        for (var i = 0; i < 100 && updated.Count == 0; i++) await Task.Delay(30);
        Assert.Single(checker.Check(paragraph, language));  // el trabajo en segundo plano sigue vivo
        Assert.True(calls >= 2);
    }

    [Fact]
    public void Chat_envia_solo_los_ultimos_turnos()
    {
        var history = Enumerable.Range(0, 40).Select(i => i % 2 == 0 ? ChatMessage.User($"pregunta {i}") : ChatMessage.Assistant($"respuesta {i}")).ToList();
        var request = AiTasks.Chat(history, "Doc", "");
        Assert.Equal(AiTasks.MaxChatTurns, request.Messages.Count(m => m.Role != "system"));
        Assert.Equal("respuesta 39", request.Messages[^1].Content);
    }

    [Fact]
    public async Task Peticiones_incluyen_el_contexto_correcto()
    {
        var (service, fake) = Ai.Create(_ => "Respuesta");
        var history = new[] { ChatMessage.User("¿De qué trata?") };
        await service.CompleteAsync(AiTasks.Chat(history, "Informe.docx", "El informe trata de ventas."));
        var request = fake.Requests.Single();
        Assert.Contains(request.Messages, m => m.Role == "system" && m.Content.Contains("Informe.docx") && m.Content.Contains("ventas"));
        Assert.Equal("¿De qué trata?", Ai.LastUser(request));
        var formula = AiTasks.Formula("suma las ventas de noviembre", "B1=Noviembre", "B14");
        Assert.Contains("B14", Ai.LastUser(formula));
        Assert.Contains("SUMA", Ai.LastUser(formula));
    }

    [Theory]
    [InlineData("Ollama", "", "llama3.2", true)]
    [InlineData("Ollama", "http://192.168.1.20:11434/v1", "llama3.2", false)]
    [InlineData("Ollama", "", "gpt-oss:120b-cloud", false)]
    [InlineData("OpenAI", "http://127.0.0.1:1234/v1", "local", true)]
    [InlineData("Anthropic", "", "x", false)]
    public void Solo_es_local_si_la_direccion_es_este_equipo(string provider, string endpoint, string model, bool local) =>
        Assert.Equal(local, AiProviderPreset.StaysOnThisPc(provider, endpoint, model));
}
