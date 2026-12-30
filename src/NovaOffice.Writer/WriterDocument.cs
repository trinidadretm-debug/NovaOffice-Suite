using System.Windows.Controls;
using System.Windows.Threading;
using NovaOffice.Core.Data;
using NovaOffice.Core.Modules;
using NovaOffice.Core.Storage;
using NovaOffice.Core.Undo;
using NovaOffice.Proofing;
using NovaOffice.Writer.IO;
using NovaOffice.Writer.Model;
using NovaOffice.Writer.Views;

namespace NovaOffice.Writer;

/// <summary>Dependencias que NovaWriter recibe del shell.</summary>
public sealed class WriterServices
{
    public required ProofingService Proofing { get; init; }
    public required Func<AppSettings> Settings { get; init; }
    public required Action<AppSettings> SaveSettings { get; init; }

    /// <summary>Muestra en la suite un documento nuevo creado por NovaWriter (cartas combinadas).</summary>
    public Action<IDocumentTab>? ShowDocument { get; init; }
}

/// <summary>Adapta la pila de deshacer del RichTextBox (ilimitada) al contrato del shell.</summary>
public sealed class RichTextUndoAdapter : IUndoRedo
{
    private RichTextBox? _rtb;

    public void Attach(RichTextBox rtb)
    {
        _rtb = rtb;
        rtb.UndoLimit = -1;
        rtb.TextChanged += (_, _) => Changed?.Invoke(this, EventArgs.Empty);
    }

    public bool CanUndo => _rtb?.CanUndo == true;
    public bool CanRedo => _rtb?.CanRedo == true;
    public bool Undo() => _rtb?.Undo() == true;
    public bool Redo() => _rtb?.Redo() == true;
    public event EventHandler? Changed;
}

/// <summary>Documento de NovaWriter abierto en una pestaña.</summary>
public sealed class WriterDocument : IDocumentTab, IPdfExportable, IAssistantTarget
{
    private static int _untitledCounter;
    private readonly Dispatcher _dispatcher = Dispatcher.CurrentDispatcher;
    private readonly string _untitledName;
    private WriterView? _view;
    private string? _displayOverride;

    public WriterDocument(WriterDocumentModel model, string? filePath, WriterServices services, bool startDirty = false,
        string? displayName = null)
    {
        Model = model;
        FilePath = filePath;
        Services = services;
        IsDirty = startDirty;
        ChangeStamp = startDirty ? 1 : 0;
        _untitledName = $"Documento {Interlocked.Increment(ref _untitledCounter)}";
        _displayOverride = filePath is null ? displayName : null;
    }

    public WriterDocumentModel Model { get; }
    public WriterServices Services { get; }
    public Guid DocumentId { get; } = Guid.NewGuid();
    public string ModuleId => KnownModules.WriterId;
    public string DisplayName => FilePath is not null ? Path.GetFileName(FilePath) : _displayOverride ?? _untitledName;
    public string? FilePath { get; private set; }
    public string SnapshotExtension => ".docx";
    public long ChangeStamp { get; private set; }
    public bool IsDirty { get; private set; }
    public RichTextUndoAdapter Undo { get; } = new();
    public IUndoRedo UndoRedo => Undo;
    public object View => _view ??= new WriterView(this);
    public object? StatusBarContent => ((WriterView)View).StatusBar;
    public event EventHandler? StateChanged;

    /// <summary>Lo llama la vista ante cualquier edición.</summary>
    public void MarkChanged()
    {
        ChangeStamp++;
        if (IsDirty) return;
        IsDirty = true;
        StateChanged?.Invoke(this, EventArgs.Empty);
    }

    public async Task WriteSnapshotAsync(Stream destination, CancellationToken cancellationToken)
    {
        // El FlowDocument sólo puede leerse en el hilo de la interfaz.
        var bytes = await _dispatcher.InvokeAsync(() => DocxWriter.ToBytes(Model), DispatcherPriority.Background, cancellationToken);
        await destination.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    public async Task SaveToAsync(string path, CancellationToken cancellationToken)
    {
        var extension = Path.GetExtension(path).ToLowerInvariant();
        long stamp = 0;
        var bytes = await _dispatcher.InvokeAsync(() =>
        {
            _view?.CommitPendingEdits();
            stamp = ChangeStamp;
            return extension switch
            {
                ".txt" => PlainFormats.WriteText(Model),
                ".rtf" => PlainFormats.WriteRtf(Model),
                ".dotx" => DocxWriter.ToBytes(Model, asTemplate: true),
                _ => DocxWriter.ToBytes(Model),
            };
        });

        await AtomicFileWriter.WriteAllBytesAsync(path, bytes, cancellationToken);
        await _dispatcher.InvokeAsync(() =>
        {
            FilePath = path;
            _displayOverride = null;
            IsDirty = ChangeStamp != stamp; // si se editó mientras se guardaba, quedan cambios
            StateChanged?.Invoke(this, EventArgs.Empty);
        });
    }

    public bool HasSelection => false;

    // ───────────── Asistente de IA ─────────────
    private Editing.WriterAssistant? _assistant;
    private Editing.WriterAssistant Assistant => _assistant ??= new Editing.WriterAssistant(((WriterView)View).TextArea, Model, MarkChanged);
    public bool HasTextSelection => Assistant.HasTextSelection;
    public bool CanReplaceSelection => true;
    public string GetSelectedText() => Assistant.GetSelectedText();
    public string GetDocumentText(int maxChars) => Assistant.GetDocumentText(maxChars);
    public void InsertText(string text) => Assistant.InsertText(text);
    public void ReplaceSelection(string text) => Assistant.ReplaceSelection(text);
    public int ApplyCorrections(IReadOnlyList<TextCorrection> corrections, bool selectionOnly) => Assistant.ApplyCorrections(corrections, selectionOnly);
    public IReadOnlyList<string> GetTranslationSegments(bool selectionOnly) => Assistant.GetTranslationSegments(selectionOnly);
    public void ApplyTranslation(IReadOnlyList<string> translated, bool selectionOnly) => Assistant.ApplyTranslation(translated, selectionOnly);

    public async Task<byte[]> ExportPdfAsync(PdfExportOptions options, CancellationToken cancellationToken) =>
        await _dispatcher.InvokeAsync(() =>
        {
            _view?.CommitPendingEdits();
            return Printing.WriterPdfExport.Export(Model, options, DisplayName);
        }, DispatcherPriority.Normal, cancellationToken);

    public static WriterDocumentModel Load(byte[] bytes, string extension) => extension.ToLowerInvariant() switch
    {
        ".txt" => PlainFormats.ReadText(bytes),
        ".rtf" => PlainFormats.ReadRtf(bytes),
        ".odt" or ".ott" => OdtReader.Read(bytes),
        _ => DocxReader.Read(bytes),
    };
}
