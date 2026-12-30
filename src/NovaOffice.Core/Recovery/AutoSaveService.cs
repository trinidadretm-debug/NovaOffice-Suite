using System.Collections.Concurrent;
using NovaOffice.Core.Storage;

namespace NovaOffice.Core.Recovery;

public enum AutoSaveState { Idle, Saving, Saved, Error }

public sealed class AutoSaveStatusEventArgs : EventArgs
{
    public AutoSaveStatusEventArgs(AutoSaveState state, DateTime? lastSavedLocal, string? error)
    {
        State = state;
        LastSavedLocal = lastSavedLocal;
        Error = error;
    }

    public AutoSaveState State { get; }
    public DateTime? LastSavedLocal { get; }
    public string? Error { get; }
}

/// <summary>
/// Guarda instantáneas de recuperación de todos los documentos abiertos cada N segundos
/// (30 por defecto). Sólo escribe documentos con cambios desde la última instantánea.
/// </summary>
public sealed class AutoSaveService : IAsyncDisposable
{
    private readonly RecoveryStore _store;
    private readonly ConcurrentDictionary<Guid, Tracked> _documents = new();
    // Cerrados por el usuario: si había una instantánea a medio escribir, se borra al terminar.
    private readonly ConcurrentDictionary<Guid, byte> _discarded = new();
    private readonly SemaphoreSlim _runGate = new(1, 1);
    private CancellationTokenSource? _loopCts;
    private Task? _loopTask;
    private TimeSpan _interval;

    public AutoSaveService(RecoveryStore store, TimeSpan interval)
    {
        _store = store;
        _interval = ClampInterval(interval);
    }

    public event EventHandler<AutoSaveStatusEventArgs>? StatusChanged;

    public TimeSpan Interval => _interval;
    public DateTime? LastSavedLocal { get; private set; }
    public AutoSaveState State { get; private set; } = AutoSaveState.Idle;
    public bool IsRunning => _loopTask is { IsCompleted: false };
    public IReadOnlyCollection<Guid> OpenDocumentIds => _documents.Keys.ToList();

    /// <summary>
    /// Empieza a proteger un documento. Si está tal como en su archivo (o recién creado y vacío) no hay nada
    /// que perder: no se copia hasta el primer cambio. Los restaurados o ya modificados se copian enseguida.
    /// </summary>
    public void Register(IRecoverableDocument document) =>
        _documents[document.DocumentId] = new Tracked(document, document is Modules.IDocumentTab { IsDirty: false } ? document.ChangeStamp : long.MinValue);

    /// <summary>Verdadero si ya existe en disco una copia de recuperación (o el archivo guardado) de este documento.</summary>
    public bool HasSafeCopy(IRecoverableDocument document) =>
        _documents.TryGetValue(document.DocumentId, out var tracked) && tracked.SavedStamp != long.MinValue;

    /// <summary>
    /// Quita un documento del autoguardado. Si se cerró de forma normal (guardado o
    /// descartado por el usuario) se borran sus instantáneas.
    /// </summary>
    public void Unregister(IRecoverableDocument document, bool discardRecoveryData = true)
    {
        _documents.TryRemove(document.DocumentId, out _);
        if (!discardRecoveryData) return;
        _discarded[document.DocumentId] = 0;
        _store.Discard(document.DocumentId);
    }

    /// <summary>Indica que el documento se guardó en su archivo; la recuperación previa ya no hace falta.</summary>
    public void MarkSavedToDisk(IRecoverableDocument document) => MarkSavedToDisk(document, document.ChangeStamp);

    /// <summary>
    /// Igual, indicando qué versión se guardó: si el usuario siguió escribiendo mientras se guardaba, esos
    /// cambios siguen pendientes para la próxima ronda de autoguardado.
    /// </summary>
    public void MarkSavedToDisk(IRecoverableDocument document, long savedStamp)
    {
        _documents[document.DocumentId] = new Tracked(document, savedStamp);
        _store.Discard(document.DocumentId);
    }

    public void Start()
    {
        if (IsRunning) return;
        _loopCts = new CancellationTokenSource();
        _loopTask = RunLoopAsync(_loopCts.Token);
    }

    public async Task StopAsync()
    {
        if (_loopCts is null) return;
        _loopCts.Cancel();
        try { if (_loopTask is not null) await _loopTask.ConfigureAwait(false); }
        catch (OperationCanceledException) { }
        _loopCts.Dispose();
        _loopCts = null;
        _loopTask = null;
    }

    public async Task ChangeIntervalAsync(TimeSpan interval)
    {
        _interval = ClampInterval(interval);
        if (IsRunning)
        {
            await StopAsync().ConfigureAwait(false);
            Start();
        }
    }

    /// <summary>Fuerza una ronda de autoguardado inmediata. Devuelve cuántos documentos escribió.</summary>
    public async Task<int> SaveNowAsync(CancellationToken ct = default)
    {
        await _runGate.WaitAsync(ct).ConfigureAwait(false);
        try
        {
            var pending = _documents.Values.Where(t => t.Document.ChangeStamp != t.SavedStamp).ToList();
            if (pending.Count == 0) return 0;

            Raise(AutoSaveState.Saving, null);
            var saved = 0;
            string? lastError = null;
            foreach (var tracked in pending)
            {
                var stamp = tracked.Document.ChangeStamp;
                try
                {
                    await _store.SaveSnapshotAsync(tracked.Document, ct).ConfigureAwait(false);
                    FinishSnapshot(tracked, stamp);
                    saved++;
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    // Se cerró o se guardó mientras tanto (su carpeta de recuperación ya no existe): no es un fallo.
                    if (!_documents.TryGetValue(tracked.Document.DocumentId, out var now) || !ReferenceEquals(now, tracked)) continue;
                    lastError = $"{tracked.Document.DisplayName}: {ex.Message}";
                    AppLog.Error($"Fallo de autoguardado en {tracked.Document.DisplayName}", ex);
                }
            }

            if (saved > 0) LastSavedLocal = DateTime.Now;
            Raise(lastError is null ? AutoSaveState.Saved : AutoSaveState.Error, lastError);
            return saved;
        }
        finally
        {
            _runGate.Release();
        }
    }

    private void FinishSnapshot(Tracked tracked, long stamp)
    {
        var id = tracked.Document.DocumentId;
        if (!_documents.TryGetValue(id, out var current))
        {
            if (_discarded.ContainsKey(id)) _store.Discard(id);
        }
        else if (ReferenceEquals(current, tracked))
            _documents.TryUpdate(id, tracked with { SavedStamp = stamp }, current);
        else if (current.SavedStamp >= stamp)
            _store.Discard(id); // el archivo se guardó mientras se escribía esta copia, que ya sobra
        // Si no, se guardó una versión anterior y esta copia pudo borrarse: la próxima ronda la repite.
    }

    public async ValueTask DisposeAsync()
    {
        await StopAsync().ConfigureAwait(false);
        _runGate.Dispose();
    }

    private async Task RunLoopAsync(CancellationToken ct)
    {
        using var timer = new PeriodicTimer(_interval);
        while (await timer.WaitForNextTickAsync(ct).ConfigureAwait(false))
        {
            try { await SaveNowAsync(ct).ConfigureAwait(false); }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex) { AppLog.Error("Error inesperado en el ciclo de autoguardado", ex); }
        }
    }

    private void Raise(AutoSaveState state, string? error)
    {
        State = state;
        StatusChanged?.Invoke(this, new AutoSaveStatusEventArgs(state, LastSavedLocal, error));
    }

    private static TimeSpan ClampInterval(TimeSpan value) =>
        value < TimeSpan.FromSeconds(5) ? TimeSpan.FromSeconds(5)
        : value > TimeSpan.FromMinutes(30) ? TimeSpan.FromMinutes(30)
        : value;

    private sealed record Tracked(IRecoverableDocument Document, long SavedStamp);
}
