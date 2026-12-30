using NovaOffice.Core.Data;
using NovaOffice.Core.Modules;
using NovaOffice.Core.Recovery;
using NovaOffice.Core.Storage;
using NovaOffice.Core.Versioning;

namespace NovaOffice.Core;

/// <summary>Raíz de composición de los servicios compartidos por todos los módulos.</summary>
public sealed class CoreServices : IAsyncDisposable
{
    public CoreServices(AppPaths paths)
    {
        Paths = paths;
        AppLog.Initialize(paths.Logs);

        // Primero: limpiar restos de guardados interrumpidos por un apagón.
        var orphans = AtomicFileWriter.CleanupOrphanTempFiles(paths.Root);
        if (orphans > 0) AppLog.Info($"Se eliminaron {orphans} archivos temporales huérfanos.");

        Session = new SessionGuard(paths.SessionLockFile);
        if (Session.PreviousSessionEndedUnexpectedly)
            AppLog.Warn("La sesión anterior terminó de forma inesperada.");

        Database = new NovaDatabase(paths.DatabaseFile);
        Settings = new SettingsService(Database);
        Recent = new RecentDocumentsService(Database);
        Templates = new TemplateCatalog(Database);
        Dictionary = new DictionaryStore(Database);

        var s = Settings.Current;
        Recovery = new RecoveryStore(paths.Recovery, s.RecoverySnapshotsPerDocument);
        Recovery.CleanupCorruptEntries();
        Versions = new VersionHistoryService(paths.Versions, s.MaxVersionsPerDocument);
        AutoSave = new AutoSaveService(Recovery, TimeSpan.FromSeconds(s.AutoSaveIntervalSeconds));
        Modules = new ModuleRegistry();

        Settings.SettingsChanged += OnSettingsChanged;
    }

    public AppPaths Paths { get; }
    public SessionGuard Session { get; }
    public NovaDatabase Database { get; }
    public SettingsService Settings { get; }
    public RecentDocumentsService Recent { get; }
    public TemplateCatalog Templates { get; }
    public DictionaryStore Dictionary { get; }
    public RecoveryStore Recovery { get; }
    public VersionHistoryService Versions { get; }
    public AutoSaveService AutoSave { get; }
    public ModuleRegistry Modules { get; }

    /// <summary>
    /// Guarda un documento de forma segura y completa el ciclo de protección:
    /// escritura atómica → versión en el historial → limpiar recuperación → recientes.
    /// </summary>
    public async Task SaveDocumentAsync(IDocumentTab document, string path, CancellationToken ct = default)
    {
        path = Path.GetFullPath(path);
        try
        {
            await Versions.ArchiveBeforeOverwriteAsync(path, ct).ConfigureAwait(false);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            AppLog.Warn($"No se pudo archivar el original de {path}", ex);
        }
        await document.SaveToAsync(path, ct).ConfigureAwait(false);
        try
        {
            await Versions.AddVersionAsync(path, ct).ConfigureAwait(false);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // El documento ya está guardado; el historial es un extra y no debe bloquear.
            AppLog.Warn($"No se pudo archivar la versión de {path}", ex);
        }
        // Si el usuario siguió editando mientras se guardaba, el documento continúa con cambios pendientes
        // y conserva su copia de recuperación.
        var stamp = document.ChangeStamp;
        if (!document.IsDirty) AutoSave.MarkSavedToDisk(document, stamp);
        try
        {
            Recent.Touch(path, document.ModuleId);
        }
        catch (Microsoft.Data.Sqlite.SqliteException ex)
        {
            AppLog.Warn("No se pudo actualizar la lista de recientes", ex);
        }
    }

    private void OnSettingsChanged(object? sender, AppSettings settings)
    {
        Recovery.SnapshotsPerDocument = settings.RecoverySnapshotsPerDocument;
        Versions.MaxVersionsPerDocument = settings.MaxVersionsPerDocument;
        var interval = TimeSpan.FromSeconds(settings.AutoSaveIntervalSeconds);
        if (interval != AutoSave.Interval)
            _ = AutoSave.ChangeIntervalAsync(interval);
    }

    /// <summary>Cierre ordenado: última ronda de autoguardado y marca de sesión limpia.</summary>
    public async ValueTask DisposeAsync()
    {
        Settings.SettingsChanged -= OnSettingsChanged;
        await AutoSave.DisposeAsync().ConfigureAwait(false);
        Session.EndCleanly();
        AppLog.Info("Cierre normal.");
    }
}
