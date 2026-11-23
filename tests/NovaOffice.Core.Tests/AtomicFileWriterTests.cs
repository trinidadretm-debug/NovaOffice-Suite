using NovaOffice.Core.Storage;

namespace NovaOffice.Core.Tests;

public class AtomicFileWriterTests
{
    [Fact]
    public async Task Crea_y_reemplaza_el_archivo()
    {
        using var dir = new TestFolder();
        var path = dir.File("doc.txt");

        await AtomicFileWriter.WriteAllTextAsync(path, "versión 1");
        await AtomicFileWriter.WriteAllTextAsync(path, "versión 2");

        Assert.Equal("versión 2", await File.ReadAllTextAsync(path));
        Assert.Empty(Directory.GetFiles(dir.Path, "*" + AtomicFileWriter.TempSuffix));
    }

    [Fact]
    public async Task Si_la_escritura_falla_el_original_queda_intacto_y_no_quedan_temporales()
    {
        using var dir = new TestFolder();
        var path = dir.File("doc.txt");
        await AtomicFileWriter.WriteAllTextAsync(path, "contenido bueno");

        await Assert.ThrowsAsync<InvalidOperationException>(() =>
            AtomicFileWriter.WriteAsync(path, async (s, ct) =>
            {
                await s.WriteAsync(new byte[1024 * 1024], ct); // medio archivo escrito…
                throw new InvalidOperationException("¡apagón!");  // …y se corta
            }));

        Assert.Equal("contenido bueno", await File.ReadAllTextAsync(path));
        Assert.Empty(Directory.GetFiles(dir.Path, "*" + AtomicFileWriter.TempSuffix));
    }

    [Fact]
    public async Task La_cancelacion_no_toca_el_original()
    {
        using var dir = new TestFolder();
        var path = dir.File("doc.txt");
        await AtomicFileWriter.WriteAllTextAsync(path, "original");
        using var cts = new CancellationTokenSource();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            AtomicFileWriter.WriteAsync(path, (s, ct) =>
            {
                cts.Cancel();
                ct.ThrowIfCancellationRequested();
                return Task.CompletedTask;
            }, cts.Token));

        Assert.Equal("original", await File.ReadAllTextAsync(path));
    }

    [Fact]
    public void Limpia_temporales_huerfanos()
    {
        using var dir = new TestFolder();
        Directory.CreateDirectory(Path.Combine(dir.Path, "sub"));
        File.WriteAllText(dir.File(".a.docx.123" + AtomicFileWriter.TempSuffix), "basura");
        File.WriteAllText(Path.Combine(dir.Path, "sub", ".b.xlsx.456" + AtomicFileWriter.TempSuffix), "basura");
        File.WriteAllText(dir.File("conservar.docx"), "ok");

        Assert.Equal(2, AtomicFileWriter.CleanupOrphanTempFiles(dir.Path));
        Assert.True(File.Exists(dir.File("conservar.docx")));
    }

    [Fact]
    public async Task Archivo_de_solo_lectura_produce_error_y_no_se_pierde()
    {
        using var dir = new TestFolder();
        var path = dir.File("solo-lectura.txt");
        await File.WriteAllTextAsync(path, "protegido");
        File.SetAttributes(path, FileAttributes.ReadOnly);
        try
        {
            await Assert.ThrowsAnyAsync<IOException>(() => AtomicFileWriter.WriteAllTextAsync(path, "nuevo"));
            Assert.Equal("protegido", await File.ReadAllTextAsync(path));
            Assert.Empty(Directory.GetFiles(dir.Path, "*" + AtomicFileWriter.TempSuffix));
        }
        finally
        {
            File.SetAttributes(path, FileAttributes.Normal);
        }
    }
}
