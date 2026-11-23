using NovaOffice.Core.Recovery;
using NovaOffice.Core.Storage;

namespace NovaOffice.Core.Tests;

public class RecoveryTests
{
    [Fact]
    public async Task Autoguardado_solo_escribe_documentos_con_cambios()
    {
        using var dir = new TestFolder();
        var store = new RecoveryStore(dir.Path);
        await using var autoSave = new AutoSaveService(store, TimeSpan.FromSeconds(30));
        var doc = new FakeDocument("hola");
        autoSave.Register(doc);

        Assert.Equal(1, await autoSave.SaveNowAsync());   // primera vez siempre
        Assert.Equal(0, await autoSave.SaveNowAsync());   // sin cambios: no escribe
        doc.Text = "hola mundo";
        Assert.Equal(1, await autoSave.SaveNowAsync());

        var recovered = Assert.Single(store.GetRecoverableDocuments());
        Assert.Equal(2, recovered.Snapshots.Count);
        Assert.Equal("hola mundo", await File.ReadAllTextAsync(recovered.GetSnapshotPath(recovered.Latest)));
    }

    [Fact]
    public async Task Tras_un_cierre_inesperado_el_documento_aparece_como_recuperable()
    {
        using var dir = new TestFolder();
        var paths = new AppPaths(dir.Path);

        // Sesión 1: se edita y "se va la luz" (nunca se llama a EndCleanly ni a Unregister).
        var session1 = new SessionGuard(paths.SessionLockFile);
        var store1 = new RecoveryStore(paths.Recovery);
        var doc = new FakeDocument("Informe de reparaciones: borrador");
        await store1.SaveSnapshotAsync(doc);
        Assert.False(session1.PreviousSessionEndedUnexpectedly);

        // Sesión 2: la app arranca de nuevo.
        var session2 = new SessionGuard(paths.SessionLockFile);
        Assert.True(session2.PreviousSessionEndedUnexpectedly);
        var recovered = Assert.Single(new RecoveryStore(paths.Recovery).GetRecoverableDocuments());
        Assert.Equal(doc.DocumentId, recovered.DocumentId);
        Assert.Equal("Documento 1", recovered.DisplayName);
        session2.EndCleanly();

        // Sesión 3: el cierre anterior fue limpio.
        using var session3 = new SessionGuard(paths.SessionLockFile);
        Assert.False(session3.PreviousSessionEndedUnexpectedly);
    }

    [Fact]
    public async Task Cerrar_normalmente_borra_la_recuperacion()
    {
        using var dir = new TestFolder();
        var store = new RecoveryStore(dir.Path);
        await using var autoSave = new AutoSaveService(store, TimeSpan.FromSeconds(30));
        var doc = new FakeDocument("x");
        autoSave.Register(doc);
        await autoSave.SaveNowAsync();

        autoSave.Unregister(doc);

        Assert.Empty(store.GetRecoverableDocuments());
    }

    [Fact]
    public async Task Instantanea_danada_se_descarta_y_se_usa_la_anterior()
    {
        using var dir = new TestFolder();
        var store = new RecoveryStore(dir.Path);
        var doc = new FakeDocument("versión buena");
        await store.SaveSnapshotAsync(doc);
        await Task.Delay(5);
        doc.Text = "versión que se dañará";
        var bad = await store.SaveSnapshotAsync(doc);

        var folder = Directory.GetDirectories(dir.Path).Single();
        await File.WriteAllTextAsync(Path.Combine(folder, bad.FileName), "basura");

        var recovered = Assert.Single(store.GetRecoverableDocuments());
        Assert.Single(recovered.Snapshots);
        Assert.Equal("versión buena", await File.ReadAllTextAsync(recovered.GetSnapshotPath(recovered.Latest)));
    }

    [Fact]
    public async Task Respeta_el_limite_de_instantaneas_por_documento()
    {
        using var dir = new TestFolder();
        var store = new RecoveryStore(dir.Path, snapshotsPerDocument: 3);
        var doc = new FakeDocument();
        for (var i = 0; i < 6; i++)
        {
            doc.Text = $"v{i}";
            await store.SaveSnapshotAsync(doc);
            await Task.Delay(2);
        }

        var recovered = Assert.Single(store.GetRecoverableDocuments());
        Assert.Equal(3, recovered.Snapshots.Count);
        Assert.Equal(4, Directory.GetFiles(recovered.Folder).Length); // 3 instantáneas + manifest
    }

    [Fact]
    public async Task Un_error_de_disco_se_informa_sin_detener_el_resto()
    {
        using var dir = new TestFolder();
        var store = new RecoveryStore(dir.Path);
        await using var autoSave = new AutoSaveService(store, TimeSpan.FromSeconds(30));
        var bad = new FakeDocument("a") { FailSnapshots = true };
        var good = new FakeDocument("b");
        autoSave.Register(bad);
        autoSave.Register(good);
        AutoSaveStatusEventArgs? last = null;
        autoSave.StatusChanged += (_, e) => last = e;

        Assert.Equal(1, await autoSave.SaveNowAsync());
        Assert.Equal(AutoSaveState.Error, last!.State);
        Assert.Contains("Disco lleno", last.Error);
        Assert.Single(store.GetRecoverableDocuments());
    }

    [Fact]
    public async Task El_temporizador_guarda_automaticamente()
    {
        using var dir = new TestFolder();
        var store = new RecoveryStore(dir.Path);
        await using var autoSave = new AutoSaveService(store, TimeSpan.FromSeconds(5));
        autoSave.Register(new FakeDocument("auto"));
        var saved = new TaskCompletionSource();
        autoSave.StatusChanged += (_, e) => { if (e.State == AutoSaveState.Saved) saved.TrySetResult(); };

        autoSave.Start();
        await saved.Task.WaitAsync(TimeSpan.FromSeconds(15));

        Assert.Single(store.GetRecoverableDocuments());
    }
}
