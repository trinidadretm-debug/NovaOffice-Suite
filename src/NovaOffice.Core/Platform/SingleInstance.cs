using System.IO.Pipes;
using System.Text;
using NovaOffice.Core.Storage;

namespace NovaOffice.Core.Platform;

/// <summary>
/// Garantiza una sola instancia por usuario. Si el usuario hace doble clic en un .docx
/// con la suite ya abierta, la segunda instancia envía la ruta por una tubería con nombre
/// y se cierra; la primera la abre en una pestaña nueva.
/// </summary>
public sealed class SingleInstance : IDisposable
{
    private readonly string _pipeName;
    private readonly Mutex _mutex;
    private readonly CancellationTokenSource _cts = new();

    public SingleInstance(string appId)
    {
        // string.GetHashCode cambia en cada proceso; se usa un hash estable del usuario.
        var suffix = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(
            Encoding.UTF8.GetBytes(Environment.UserDomainName + "\\" + Environment.UserName)))[..12];
        _pipeName = $"{appId}.Pipe.{suffix}";
        _mutex = new Mutex(initiallyOwned: true, $@"Local\{appId}.Mutex.{suffix}", out var createdNew);
        IsFirstInstance = createdNew;
    }

    public bool IsFirstInstance { get; }

    /// <summary>Se dispara (en un hilo de fondo) con los argumentos enviados por otra instancia.</summary>
    public event EventHandler<string[]>? ArgumentsReceived;

    public void StartListening() => _ = ListenAsync(_cts.Token);

    /// <summary>Envía los argumentos a la instancia principal. Devuelve false si no respondió.</summary>
    public bool SendToFirstInstance(string[] args, int timeoutMs = 3000)
    {
        try
        {
            using var client = new NamedPipeClientStream(".", _pipeName, PipeDirection.Out);
            client.Connect(timeoutMs);
            var payload = Encoding.UTF8.GetBytes(string.Join('\n', args.Length == 0 ? new[] { "--activate" } : args));
            client.Write(payload);
            client.Flush();
            return true;
        }
        catch (TimeoutException) { return false; }
        catch (IOException) { return false; }
        // La otra instancia se ejecuta con otros permisos (por ejemplo, como administrador).
        catch (UnauthorizedAccessException) { return false; }
    }

    private async Task ListenAsync(CancellationToken ct)
    {
        while (!ct.IsCancellationRequested)
        {
            try
            {
                await using var server = new NamedPipeServerStream(_pipeName, PipeDirection.In, 1,
                    PipeTransmissionMode.Byte, PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
                await server.WaitForConnectionAsync(ct).ConfigureAwait(false);
                using var reader = new StreamReader(server, Encoding.UTF8);
                var text = await reader.ReadToEndAsync(ct).ConfigureAwait(false);
                var args = text.Split('\n', StringSplitOptions.RemoveEmptyEntries);
                ArgumentsReceived?.Invoke(this, args);
            }
            catch (OperationCanceledException) { return; }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                AppLog.Warn("Error en la tubería de instancia única", ex);
                // Si no se puede crear la tubería, insistir sin pausa ocuparía un núcleo entero.
                try { await Task.Delay(1000, ct).ConfigureAwait(false); }
                catch (OperationCanceledException) { return; }
            }
        }
    }

    public void Dispose()
    {
        _cts.Cancel();
        if (IsFirstInstance)
        {
            try { _mutex.ReleaseMutex(); } catch (ApplicationException) { }
        }
        _mutex.Dispose();
        _cts.Dispose();
    }
}
