using System.Net;
using System.Net.Http;
using System.Text;

namespace NovaOffice.AI.Tests;

/// <summary>Los modelos recientes rechazan parámetros clásicos: la suite corrige la petición y reintenta.</summary>
public class AdaptTests
{
    private sealed class Picky(string forbidden, string message, string ok) : HttpMessageHandler
    {
        public List<string> Bodies { get; } = new();

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var body = await request.Content!.ReadAsStringAsync(cancellationToken);
            Bodies.Add(body);
            return body.Contains(forbidden)
                ? new HttpResponseMessage(HttpStatusCode.BadRequest) { Content = new StringContent("{\"error\":{\"message\":\"" + message + "\"}}", Encoding.UTF8) }
                : new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(ok, Encoding.UTF8) };
        }
    }

    private static readonly ChatRequest Request = new(new[] { ChatMessage.User("hola") });

    private static async Task<string> Read(IChatProvider provider)
    {
        var text = "";
        await foreach (var part in provider.StreamAsync(Request, CancellationToken.None)) text += part;
        return text;
    }

    [Fact]
    public async Task OpenAiSwitchesToMaxCompletionTokens()
    {
        var handler = new Picky("\"max_tokens\"", "Unsupported parameter: use 'max_completion_tokens' instead.", "data: {\"choices\":[{\"delta\":{\"content\":\"ok\"}}]}\n\n");
        Assert.Equal("ok", await Read(new OpenAiCompatibleProvider(new HttpClient(handler), "http://localhost/v1", "m", "")));
        Assert.Contains("max_completion_tokens", handler.Bodies[^1]);
        Assert.Equal(2, handler.Bodies.Count);
    }

    [Fact]
    public async Task AnthropicDropsTemperature()
    {
        var handler = new Picky("temperature", "temperature is deprecated for this model.", "data: {\"type\":\"content_block_delta\",\"delta\":{\"text\":\"ok\"}}\n\n");
        Assert.Equal("ok", await Read(new AnthropicProvider(new HttpClient(handler), "http://localhost/v1", "m", "k")));
        Assert.Equal(2, handler.Bodies.Count);
    }

    [Fact]
    public async Task OtherErrorsAreNotRetried()
    {
        var handler = new Picky("hola", "bad request", "");
        await Assert.ThrowsAsync<AiUnavailableException>(() => Read(new OpenAiCompatibleProvider(new HttpClient(handler), "http://localhost/v1", "m", "")));
        Assert.Single(handler.Bodies);
    }
}
