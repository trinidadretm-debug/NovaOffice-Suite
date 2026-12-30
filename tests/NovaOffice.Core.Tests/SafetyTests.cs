using System.IO.Compression;
using System.Net;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Text;
using NovaOffice.Core.Data;
using NovaOffice.Core.Platform;
using NovaOffice.Core.Recovery;
using NovaOffice.Core.Storage;
using NovaOffice.Core.Versioning;

namespace NovaOffice.Core.Tests;

[System.Runtime.Versioning.SupportedOSPlatform("windows")]
public class SafetyTests
{
    [Fact]
    public async Task Un_documento_recien_abierto_sin_cambios_no_se_copia()
    {
        using var dir = new TestFolder();
        var store = new RecoveryStore(dir.Path);
        await using var autoSave = new AutoSaveService(store, TimeSpan.FromSeconds(30));
        var doc = new FakeDocument("como en el disco", Path.Combine(dir.Path, "a.txt"));
        autoSave.Register(doc);
        Assert.Equal(0, await autoSave.SaveNowAsync());
        Assert.True(autoSave.HasSafeCopy(doc)); // su archivo
        doc.Text = "cambio";
        Assert.Equal(1, await autoSave.SaveNowAsync());
    }

    [Fact]
    public async Task El_original_se_archiva_antes_de_sobrescribirlo_y_solo_si_es_nuevo()
    {
        using var dir = new TestFolder();
        var versions = new VersionHistoryService(Path.Combine(dir.Path, "v"));
        var file = Path.Combine(dir.Path, "a.docx");
        Assert.False(await versions.ArchiveBeforeOverwriteAsync(file)); // aún no existe
        await File.WriteAllTextAsync(file, "original de Word");
        Assert.True(await versions.ArchiveBeforeOverwriteAsync(file));
        Assert.False(await versions.ArchiveBeforeOverwriteAsync(file)); // ya está archivado
        await File.WriteAllTextAsync(file, "original de WORD"); // mismo tamaño, cambiado por fuera
        Assert.True(await versions.ArchiveBeforeOverwriteAsync(file));
        Assert.Equal(2, versions.GetVersions(file).Count);
    }

    [Fact]
    public async Task Guardar_conserva_los_permisos_propios_del_archivo()
    {
        if (!OperatingSystem.IsWindows()) return;
        using var dir = new TestFolder();
        var file = Path.Combine(dir.Path, "a.txt");
        await File.WriteAllTextAsync(file, "1");
        var created = new DateTime(2020, 1, 2, 3, 4, 5, DateTimeKind.Utc);
        var info = new FileInfo(file);
        var security = info.GetAccessControl();
        var everyone = new SecurityIdentifier(WellKnownSidType.WorldSid, null);
        security.AddAccessRule(new FileSystemAccessRule(everyone, FileSystemRights.ReadAttributes, AccessControlType.Allow));
        info.SetAccessControl(security);
        info.CreationTimeUtc = created;
        info.Attributes |= FileAttributes.Hidden;

        await AtomicFileWriter.WriteAllTextAsync(file, "2");

        info = new FileInfo(file);
        Assert.Equal("2", await File.ReadAllTextAsync(file));
        Assert.Contains(info.GetAccessControl().GetAccessRules(true, false, typeof(SecurityIdentifier)).Cast<FileSystemAccessRule>(), r => r.IdentityReference == everyone);
        Assert.Equal(created, info.CreationTimeUtc);
        Assert.True(info.Attributes.HasFlag(FileAttributes.Hidden));
    }

    [Fact]
    public void Cada_proveedor_de_IA_usa_su_propia_clave()
    {
        var s = new AppSettings { AiProvider = "OpenAI", AiApiKey = "clave-a" }; // como la guardaba la 0.6
        s.Normalize();
        s.UseAiProvider("Anthropic");
        Assert.Equal("", s.AiApiKey);
        s.UseAiProvider("Anthropic", "clave-b");
        var copy = s.Clone();
        copy.UseAiProvider("OpenAI");
        Assert.Equal("clave-a", copy.AiApiKey);
        copy.UseAiProvider("OpenAI", "otra");
        Assert.Equal("clave-a", s.AiApiKeys["OpenAI"]); // la copia no toca el original
        copy.UseAiProvider("Anthropic");
        Assert.Equal("clave-b", copy.AiApiKey);
    }

    [Theory]
    [InlineData("""{"tag_name":"v0.7.0"}""", "0.7.0")]
    [InlineData("""{"tag_name":"v0.6.1"}""", null)]
    [InlineData("""{"tag_name":"v0.5.9"}""", null)]
    [InlineData("""{"tag_name":"nightly"}""", null)]
    [InlineData("""{"message":"Not Found"}""", null)]
    public void Reconoce_una_version_nueva(string json, string? expected) =>
        Assert.Equal(expected, UpdateChecker.Newer(json, new Version(0, 6, 1, 0))?.Version);

    [Fact]
    public async Task Sin_conexion_la_consulta_de_version_no_falla() =>
        Assert.Null(await UpdateChecker.CheckAsync(new Version(0, 6, 1), new Offline()));

    private sealed class Offline : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) =>
            throw new HttpRequestException("sin red", null, HttpStatusCode.ServiceUnavailable);
    }

    private static IReadOnlyList<string> Scan(string extension, params (string Name, string Text)[] parts)
    {
        var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
            foreach (var (name, text) in parts)
            {
                using var s = zip.CreateEntry(name).Open();
                s.Write(Encoding.UTF8.GetBytes(text));
            }
        ms.Position = 0;
        return OfficeLossScanner.Scan(ms, extension);
    }

    [Fact]
    public void Avisa_de_lo_que_no_se_conserva()
    {
        const string x = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"";
        Assert.Equal(new[] { "algunos formatos condicionales", "comentarios y notas de las celdas", "hipervínculos", "macros" }, Scan(".xlsx",
            ("xl/worksheets/sheet1.xml", $"<worksheet {x}><sheetData><row><c><f>1</f></c></row></sheetData><conditionalFormatting><cfRule type=\"iconSet\"/><cfRule type=\"cellIs\"/></conditionalFormatting><hyperlinks><hyperlink ref=\"A1\"/></hyperlinks></worksheet>"),
            ("xl/comments1.xml", $"<comments {x}/>"), ("xl/vbaProject.bin", "x")));

        const string w = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        Assert.Equal(new[] { "campos automáticos (quedan como texto)", "cuadros de texto", "secciones con distinto diseño de página (queda el de la última)" }, Scan(".docx",
            ("word/document.xml", $"<w:document {w}><w:body><w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> RE</w:instrText></w:r><w:r><w:instrText>F x</w:instrText></w:r></w:p><w:p><w:txbxContent/><w:fldSimple w:instr=\" PAGE \"/></w:p><w:sectPr/></w:body></w:document>")));

        const string p = "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
        Assert.Equal(new[] { "diagramas SmartArt", "formas libres (quedan como rectángulos)" }, Scan(".pptx",
            ("ppt/slides/slide1.xml", $"<p:sld {p}><a:custGeom/><p:cTn presetClass=\"entr\"/></p:sld>"), ("ppt/diagrams/data1.xml", "<x/>")));
        Assert.Empty(Scan(".xlsx", ("xl/worksheets/sheet1.xml", "<roto")));
    }

    [Fact]
    public void Un_archivo_que_no_es_de_Office_no_avisa_ni_falla()
    {
        using var dir = new TestFolder();
        var file = Path.Combine(dir.Path, "a.docx");
        File.WriteAllText(file, "no es un zip");
        Assert.Empty(OfficeLossScanner.Scan(file));
        Assert.Empty(OfficeLossScanner.Scan(Path.Combine(dir.Path, "no-existe.xlsx")));
    }
}
