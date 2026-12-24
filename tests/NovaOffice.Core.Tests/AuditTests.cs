using NovaOffice.Core.Data;
using NovaOffice.Core.Recovery;
using NovaOffice.Core.Storage;
using NovaOffice.Core.Undo;

namespace NovaOffice.Core.Tests;

/// <summary>Casos encontrados en la auditoría: carreras entre guardar, cerrar y autoguardar, y datos dañados.</summary>
public class AuditTests
{
    [Fact]
    public async Task Cerrar_durante_un_autoguardado_no_deja_una_recuperacion_fantasma()
    {
        using var dir = new TestFolder();
        var store = new RecoveryStore(dir.Path);
        await using var autoSave = new AutoSaveService(store, TimeSpan.FromSeconds(30));
        var doc = new FakeDocument("x");
        autoSave.Register(doc);
        doc.DuringSnapshot = () => autoSave.Unregister(doc);

        await autoSave.SaveNowAsync();

        Assert.Empty(store.GetRecoverableDocuments());
    }

    [Fact]
    public async Task Guardar_durante_un_autoguardado_no_deja_una_recuperacion_sobrante()
    {
        using var dir = new TestFolder();
        var store = new RecoveryStore(dir.Path);
        await using var autoSave = new AutoSaveService(store, TimeSpan.FromSeconds(30));
        var doc = new FakeDocument("x");
        autoSave.Register(doc);
        doc.DuringSnapshot = () => autoSave.MarkSavedToDisk(doc);

        await autoSave.SaveNowAsync();

        Assert.Empty(store.GetRecoverableDocuments());
    }

    [Fact]
    public async Task Lo_escrito_mientras_se_guarda_sigue_pendiente_y_protegido()
    {
        using var dir = new TestFolder();
        await using var core = new CoreServices(new AppPaths(dir.File("app")));
        var doc = new FakeDocument("antes");
        core.AutoSave.Register(doc);
        doc.DuringSave = () => doc.Text = "antes y después";
        var path = dir.File("d.txt");

        await core.SaveDocumentAsync(doc, path);

        Assert.Equal("antes", await File.ReadAllTextAsync(path));
        Assert.True(doc.IsDirty);
        Assert.Equal(1, await core.AutoSave.SaveNowAsync());
        var recovered = Assert.Single(core.Recovery.GetRecoverableDocuments());
        Assert.Equal("antes y después", await File.ReadAllTextAsync(recovered.GetSnapshotPath(recovered.Latest)));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("{ roto")]
    public async Task Un_manifiesto_danado_no_borra_las_copias_buenas(string? manifest)
    {
        using var dir = new TestFolder();
        var folder = Directory.CreateDirectory(dir.File(Guid.NewGuid().ToString("N"))).FullName;
        await File.WriteAllTextAsync(Path.Combine(folder, "20260101-100000-000.docx"), "copia válida");
        if (manifest is not null) await File.WriteAllTextAsync(Path.Combine(folder, "manifest.json"), manifest);

        var store = new RecoveryStore(dir.Path);
        store.CleanupCorruptEntries();

        var recovered = Assert.Single(store.GetRecoverableDocuments());
        Assert.Equal("copia válida", await File.ReadAllTextAsync(recovered.GetSnapshotPath(recovered.Latest)));
    }

    [Fact]
    public async Task Una_base_de_datos_danada_se_aparta_y_la_suite_arranca()
    {
        using var dir = new TestFolder();
        var file = dir.File("nova.db");
        await File.WriteAllTextAsync(file, new string('x', 8192));

        var db = new NovaDatabase(file);

        using (var c = db.Open())
        using (var cmd = c.CreateCommand())
        {
            cmd.CommandText = "PRAGMA integrity_check";
            Assert.Equal("ok", cmd.ExecuteScalar());
        }
        Assert.Contains(Directory.GetFiles(dir.Path), f => f.Contains(".danada-"));
    }

    [Fact]
    public void Si_deshacer_falla_no_se_pierde_el_historial()
    {
        var undo = new UndoRedoManager();
        var fail = true;
        var value = 1;
        undo.Push(new DelegateAction("cambio", () => value = 1, () => { if (fail) throw new InvalidOperationException(); value = 0; }));

        Assert.Throws<InvalidOperationException>(() => undo.Undo());
        Assert.True(undo.CanUndo);
        fail = false;
        undo.Undo();
        Assert.Equal(0, value);
        undo.Redo();
        Assert.Equal(1, value);
    }
}
