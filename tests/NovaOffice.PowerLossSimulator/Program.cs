using System.Security.Cryptography;
using NovaOffice.Core.Storage;

namespace NovaOffice.PowerLossSimulator;

/// <summary>
/// Simulador de apagón: reescribe sin parar un archivo grande con AtomicFileWriter.
/// La prueba automática (o una persona) mata el proceso en mitad de la escritura y
/// comprueba que el archivo sigue siendo válido.
///
/// Uso:  NovaOffice.PowerLossSimulator escribir &lt;archivo&gt; [megabytes]
///       NovaOffice.PowerLossSimulator verificar &lt;archivo&gt;
/// </summary>
public static class Program
{
    public static async Task<int> Main(string[] args)
    {
        if (args.Length < 2)
        {
            Console.Error.WriteLine("Uso: escribir <archivo> [MB] | verificar <archivo>");
            return 2;
        }

        var path = args[1];
        switch (args[0])
        {
            case "escribir":
                var megabytes = args.Length > 2 ? int.Parse(args[2]) : 8;
                long generation = Payload.TryRead(path, out var existing) ? existing : 0;
                Console.WriteLine("LISTO");
                while (true)
                {
                    generation++;
                    var bytes = Payload.Create(generation, megabytes * 1024 * 1024);
                    await AtomicFileWriter.WriteAllBytesAsync(path, bytes);
                    Console.WriteLine($"GEN {generation}");
                }
            case "verificar":
                if (Payload.TryRead(path, out var gen))
                {
                    Console.WriteLine($"OK: archivo íntegro, generación {gen}");
                    return 0;
                }
                Console.WriteLine("DAÑADO: el archivo no es válido");
                return 1;
            default:
                Console.Error.WriteLine("Comando desconocido.");
                return 2;
        }
    }
}

/// <summary>Formato: [8 bytes generación][cuerpo pseudoaleatorio][32 bytes SHA-256 de lo anterior].</summary>
public static class Payload
{
    public static byte[] Create(long generation, int bodySize)
    {
        var data = new byte[8 + bodySize + 32];
        BitConverter.TryWriteBytes(data.AsSpan(0, 8), generation);
        new Random(unchecked((int)generation)).NextBytes(data.AsSpan(8, bodySize));
        SHA256.HashData(data.AsSpan(0, 8 + bodySize), data.AsSpan(8 + bodySize));
        return data;
    }

    public static bool TryRead(string path, out long generation)
    {
        generation = 0;
        // «En uso» no es «dañado»: un proceso recién terminado o el antivirus pueden retener el archivo un instante.
        // Sólo se reintenta la lectura; si el contenido no es válido, falla a la primera.
        byte[] data;
        for (var attempt = 1; ; attempt++)
        {
            if (!File.Exists(path)) return false;
            try
            {
                data = File.ReadAllBytes(path);
                break;
            }
            catch (IOException) when (attempt < 50) { Thread.Sleep(100); }
        }
        if (data.Length < 40) return false;
        var hash = SHA256.HashData(data.AsSpan(0, data.Length - 32));
        if (!hash.AsSpan().SequenceEqual(data.AsSpan(data.Length - 32))) return false;
        generation = BitConverter.ToInt64(data, 0);
        return true;
    }
}
