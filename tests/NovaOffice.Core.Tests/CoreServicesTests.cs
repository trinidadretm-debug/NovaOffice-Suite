using NovaOffice.Core.Data;
using NovaOffice.Core.Modules;
using NovaOffice.Core.Storage;
using NovaOffice.Core.Undo;

namespace NovaOffice.Core.Tests;

public class CoreServicesTests
{
    [Fact]
    public async Task Guardar_crea_version_limpia_recuperacion_y_agrega_a_recientes()
    {
        using var dir = new TestFolder();
        await using var core = new CoreServices(new AppPaths(Path.Combine(dir.Path, "app")));
        var doc = new FakeDocument("texto");
        core.AutoSave.Register(doc);
        await core.AutoSave.SaveNowAsync();
        Assert.Single(core.Recovery.GetRecoverableDocuments());

        var target = dir.File("informe.txt");
        await core.SaveDocumentAsync(doc, target);

        Assert.Equal("texto", await File.ReadAllTextAsync(target));
        Assert.Empty(core.Recovery.GetRecoverableDocuments());
        Assert.Single(core.Versions.GetVersions(target));
        Assert.Equal(target, core.Recent.GetRecent().Single().Path);
    }

    [Fact]
    public async Task Historial_conserva_las_ultimas_20_versiones_y_permite_restaurar()
    {
        using var dir = new TestFolder();
        await using var core = new CoreServices(new AppPaths(Path.Combine(dir.Path, "app")));
        var doc = new FakeDocument();
        var target = dir.File("presupuesto.txt");

        for (var i = 1; i <= 25; i++)
        {
            doc.Text = $"versión {i}";
            await core.SaveDocumentAsync(doc, target);
            await Task.Delay(2);
        }

        var versions = core.Versions.GetVersions(target);
        Assert.Equal(20, versions.Count);
        Assert.Equal("versión 25", await File.ReadAllTextAsync(core.Versions.GetVersionFilePath(target, versions[0])));

        await core.Versions.RestoreAsync(target, versions[^1]);   // la más antigua conservada: v6
        Assert.Equal("versión 6", await File.ReadAllTextAsync(target));
        // La restauración archivó el estado anterior, así que también se puede deshacer.
        Assert.Equal("versión 25", await File.ReadAllTextAsync(
            core.Versions.GetVersionFilePath(target, core.Versions.GetVersions(target)[0])));
    }

    [Fact]
    public async Task Configuracion_se_guarda_y_se_normaliza()
    {
        using var dir = new TestFolder();
        var paths = new AppPaths(Path.Combine(dir.Path, "app"));
        await using (var core = new CoreServices(paths))
        {
            var s = core.Settings.Current.Clone();
            s.AutoSaveIntervalSeconds = 2;  // fuera de rango
            s.Theme = AppTheme.Dark;
            s.AiModel = "llama3.2:3b";
            core.Settings.Save(s);
            Assert.Equal(TimeSpan.FromSeconds(5), core.AutoSave.Interval);
        }

        await using var reopened = new CoreServices(paths);
        Assert.Equal(5, reopened.Settings.Current.AutoSaveIntervalSeconds);
        Assert.Equal(AppTheme.Dark, reopened.Settings.Current.Theme);
        Assert.Equal("llama3.2:3b", reopened.Settings.Current.AiModel);
        Assert.False(reopened.Session.PreviousSessionEndedUnexpectedly);
    }

    [Fact]
    public async Task Recientes_fijar_quitar_y_plantillas_integradas()
    {
        using var dir = new TestFolder();
        await using var core = new CoreServices(new AppPaths(Path.Combine(dir.Path, "app")));
        core.Recent.Touch(dir.File("a.docx"), KnownModules.WriterId);
        await Task.Delay(5);
        core.Recent.Touch(dir.File("b.xlsx"), KnownModules.CalcId);
        core.Recent.SetPinned(dir.File("a.docx"), true);

        var recent = core.Recent.GetRecent();
        Assert.Equal("a.docx", recent[0].DisplayName);  // fijado primero
        Assert.True(recent[0].Pinned);
        core.Recent.Remove(dir.File("b.xlsx"));
        Assert.Single(core.Recent.GetRecent());

        var templates = core.Templates.GetAll();
        Assert.Equal(TemplateCatalog.BuiltIn.Count, templates.Count);
        Assert.Contains(templates, t => t.Name == "Factura" && t.ModuleId == KnownModules.CalcId);
    }

    [Fact]
    public async Task Diccionario_personal_y_autocorreccion()
    {
        using var dir = new TestFolder();
        await using var core = new CoreServices(new AppPaths(Path.Combine(dir.Path, "app")));
        core.Dictionary.AddPersonalWord("Bávaro", "es-DO");
        core.Dictionary.AddPersonalWord("Bávaro", "es-DO");
        core.Dictionary.SetAutoCorrectEntry("recomendo", "recomendó");

        Assert.Single(core.Dictionary.GetPersonalWords("es-DO"));
        Assert.Equal("recomendó", core.Dictionary.GetAutoCorrectEntries()["recomendo"]);
    }
}

public class UndoRedoTests
{
    [Fact]
    public void Deshacer_rehacer_y_transacciones()
    {
        var value = 0;
        var undo = new UndoRedoManager();
        undo.Execute(new DelegateAction("+1", () => value++, () => value--));
        using (undo.BeginTransaction("+10"))
        {
            for (var i = 0; i < 10; i++)
                undo.Execute(new DelegateAction("+1", () => value++, () => value--));
        }

        Assert.Equal(11, value);
        Assert.Equal(2, undo.UndoCount);
        undo.Undo();
        Assert.Equal(1, value);
        undo.Redo();
        Assert.Equal(11, value);
        undo.Undo();
        undo.Undo();
        Assert.Equal(0, value);
        Assert.False(undo.CanUndo);

        undo.Execute(new DelegateAction("+5", () => value += 5, () => value -= 5));
        Assert.False(undo.CanRedo); // una acción nueva invalida el rehacer
    }

    [Fact]
    public void Ilimitado_por_defecto()
    {
        var undo = new UndoRedoManager();
        for (var i = 0; i < 10_000; i++) undo.Push(new DelegateAction("x", () => { }, () => { }));
        Assert.Equal(10_000, undo.UndoCount);
    }
}
