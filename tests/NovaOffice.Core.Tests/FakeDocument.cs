using System.Text;
using NovaOffice.Core.Modules;
using NovaOffice.Core.Recovery;
using NovaOffice.Core.Storage;
using NovaOffice.Core.Undo;

namespace NovaOffice.Core.Tests;

/// <summary>Documento de texto mínimo para probar el ciclo de protección sin interfaz.</summary>
public sealed class FakeDocument : IDocumentTab
{
    private string _text;

    public FakeDocument(string text = "", string? filePath = null)
    {
        _text = text;
        FilePath = filePath;
        IsDirty = filePath is null && text.Length > 0; // texto que aún no está en ningún archivo
    }

    public Guid DocumentId { get; } = Guid.NewGuid();
    public string ModuleId => KnownModules.WriterId;
    public string DisplayName => FilePath is null ? "Documento 1" : Path.GetFileName(FilePath);
    public string? FilePath { get; private set; }
    public string SnapshotExtension => ".txt";
    public long ChangeStamp { get; private set; }
    public bool IsDirty { get; private set; }
    public object View => this;
    public UndoRedoManager Undo { get; } = new();
    public IUndoRedo UndoRedo => Undo;
    public object? StatusBarContent => null;
    public event EventHandler? StateChanged;
    public bool FailSnapshots { get; set; }
    public Action? DuringSnapshot { get; set; }
    public Action? DuringSave { get; set; }

    public string Text
    {
        get => _text;
        set
        {
            _text = value;
            ChangeStamp++;
            IsDirty = true;
            StateChanged?.Invoke(this, EventArgs.Empty);
        }
    }

    public async Task WriteSnapshotAsync(Stream destination, CancellationToken cancellationToken)
    {
        if (FailSnapshots) throw new IOException("Disco lleno (simulado)");
        await destination.WriteAsync(Encoding.UTF8.GetBytes(_text), cancellationToken);
        DuringSnapshot?.Invoke();
    }

    public async Task SaveToAsync(string path, CancellationToken cancellationToken)
    {
        var stamp = ChangeStamp;
        await AtomicFileWriter.WriteAllTextAsync(path, _text, cancellationToken);
        DuringSave?.Invoke();
        FilePath = path;
        IsDirty = ChangeStamp != stamp;
        StateChanged?.Invoke(this, EventArgs.Empty);
    }
}
