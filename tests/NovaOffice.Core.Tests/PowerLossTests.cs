using System.Diagnostics;
using NovaOffice.Core.Storage;
using NovaOffice.PowerLossSimulator;
using Xunit.Abstractions;

namespace NovaOffice.Core.Tests;

/// <summary>
/// Prueba de apagón: un proceso aparte reescribe un archivo de 8 MB en bucle y lo matamos
/// de golpe (Process.Kill, equivalente a quitar la corriente para la aplicación) en momentos
/// aleatorios. Después de cada "apagón" el archivo debe estar íntegro.
/// </summary>
public class PowerLossTests
{
    private readonly ITestOutputHelper _output;

    public PowerLossTests(ITestOutputHelper output) => _output = output;

    [Fact]
    public async Task El_documento_sobrevive_a_20_apagones_durante_el_guardado()
    {
        using var dir = new TestFolder();
        var path = dir.File("contrato.bin");
        await AtomicFileWriter.WriteAllBytesAsync(path, Payload.Create(0, 1024));

        var simulator = typeof(Payload).Assembly.Location;
        var random = new Random(1234);
        long lastGeneration = 0;

        for (var round = 1; round <= 20; round++)
        {
            using var process = Process.Start(new ProcessStartInfo("dotnet", $"\"{simulator}\" escribir \"{path}\" 8")
            {
                RedirectStandardOutput = true,
                UseShellExecute = false,
                CreateNoWindow = true,
            })!;

            Assert.Equal("LISTO", await process.StandardOutput.ReadLineAsync());
            await Task.Delay(random.Next(30, 400));
            process.Kill(entireProcessTree: true);
            await process.WaitForExitAsync();

            Assert.True(Payload.TryRead(path, out var generation), $"Archivo dañado tras el apagón #{round}");
            Assert.True(generation >= lastGeneration, "Nunca debe volver a una versión anterior");
            lastGeneration = generation;
            _output.WriteLine($"Apagón #{round}: archivo íntegro en la generación {generation}");
        }

        // Al "volver la luz" la suite limpia los temporales a medio escribir.
        var orphans = AtomicFileWriter.CleanupOrphanTempFiles(dir.Path);
        _output.WriteLine($"Temporales huérfanos eliminados: {orphans}");
        Assert.Empty(Directory.GetFiles(dir.Path, "*" + AtomicFileWriter.TempSuffix));
        Assert.True(Payload.TryRead(path, out _));
    }
}
