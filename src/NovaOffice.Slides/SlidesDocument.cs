using System.Windows.Threading;
using NovaOffice.Core.Data;
using NovaOffice.Core.Modules;
using NovaOffice.Core.Storage;
using NovaOffice.Core.Undo;
using NovaOffice.Proofing;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Engine.IO;
using NovaOffice.Slides.Views;

namespace NovaOffice.Slides;

/// <summary>Dependencias que NovaSlides recibe del shell.</summary>
public sealed class SlidesServices
{
    public required ProofingService Proofing { get; init; }
    public required Func<AppSettings> Settings { get; init; }
    public required Action<AppSettings> SaveSettings { get; init; }
}

/// <summary>Deshacer un cambio: guarda una copia de la presentación antes y después.</summary>
internal sealed class PresentationChange : IUndoableAction
{
    private readonly Presentation _target;
    private readonly Presentation _before;
    private readonly Presentation _after;
    private readonly int _indexBefore;
    private readonly int _indexAfter;
    private readonly Action<int> _restored;

    public PresentationChange(string description, Presentation target, Presentation before, Presentation after, int indexBefore, int indexAfter, Action<int> restored)
    {
        Description = description;
        _target = target;
        _before = before;
        _after = after;
        _indexBefore = indexBefore;
        _indexAfter = indexAfter;
        _restored = restored;
    }

    public string Description { get; }

    public void Undo()
    {
        _target.RestoreFrom(_before);
        _restored(_indexBefore);
    }

    public void Redo()
    {
        _target.RestoreFrom(_after);
        _restored(_indexAfter);
    }
}

/// <summary>
/// Deshacer del shell: mientras se edita un texto usa la pila del editor; si no, la de la presentación.
/// </summary>
internal sealed class SlidesUndoAdapter : IUndoRedo
{
    private readonly UndoRedoManager _manager;
    private readonly Func<SlideCanvas?> _canvas;

    public SlidesUndoAdapter(UndoRedoManager manager, Func<SlideCanvas?> canvas)
    {
        _manager = manager;
        _canvas = canvas;
        manager.Changed += (_, _) => Changed?.Invoke(this, EventArgs.Empty);
    }

    private SlideCanvas? Editing => _canvas() is { IsEditingText: true } c ? c : null;

    public bool CanUndo => Editing?.Editor.CanUndo == true || _manager.CanUndo;
    public bool CanRedo => Editing?.Editor.CanRedo == true || _manager.CanRedo;

    public bool Undo()
    {
        if (Editing is { } c)
        {
            if (c.Editor.CanUndo) return c.Editor.Undo();
            c.EndTextEdit();
        }
        return _manager.Undo();
    }

    public bool Redo()
    {
        if (Editing is { } c)
        {
            if (c.Editor.CanRedo) return c.Editor.Redo();
            c.EndTextEdit();
        }
        return _manager.Redo();
    }

    public void RaiseChanged() => Changed?.Invoke(this, EventArgs.Empty);

    public event EventHandler? Changed;
}

/// <summary>Presentación de NovaSlides abierta en una pestaña.</summary>
public sealed class SlidesDocument : IDocumentTab, IPdfExportable, IAssistantTarget, IPresentationAssistantTarget
{
    private static int _untitledCounter;
    private readonly Dispatcher _dispatcher = Dispatcher.CurrentDispatcher;
    private readonly string _untitledName;
    private readonly SlidesUndoAdapter _undoAdapter;
    private SlidesView? _view;
    private string? _displayOverride;

    public SlidesDocument(Presentation presentation, string? filePath, SlidesServices services, bool startDirty = false, string? displayName = null)
    {
        Presentation = presentation;
        FilePath = filePath;
        Services = services;
        IsDirty = startDirty;
        ChangeStamp = startDirty ? 1 : 0;
        _untitledName = $"Presentación {Interlocked.Increment(ref _untitledCounter)}";
        _displayOverride = filePath is null ? displayName : null;
        _undoAdapter = new SlidesUndoAdapter(Undo, () => _view?.Canvas);
        Undo.Changed += (_, _) => MarkChanged();
    }

    public Presentation Presentation { get; }
    public SlidesServices Services { get; }
    public Guid DocumentId { get; } = Guid.NewGuid();
    public string ModuleId => KnownModules.SlidesId;
    public string DisplayName => FilePath is not null ? Path.GetFileName(FilePath) : _displayOverride ?? _untitledName;
    public string? FilePath { get; private set; }
    public string SnapshotExtension => ".pptx";
    public long ChangeStamp { get; private set; }
    public bool IsDirty { get; private set; }
    public UndoRedoManager Undo { get; } = new();
    public IUndoRedo UndoRedo => _undoAdapter;
    public object View => _view ??= new SlidesView(this);
    public object? StatusBarContent => ((SlidesView)View).StatusBar;
    public event EventHandler? StateChanged;

    /// <summary>Se llama al escribir dentro de un texto (aún sin confirmar) para que el autoguardado lo recoja.</summary>
    public void MarkTyping()
    {
        MarkChanged();
        _undoAdapter.RaiseChanged();
    }

    public void MarkChanged()
    {
        ChangeStamp++;
        if (IsDirty) return;
        IsDirty = true;
        StateChanged?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>Copia para guardar: incluye el texto que se está escribiendo y las notas sin confirmar.</summary>
    private Presentation SnapshotForSave() => _view?.ViewModel.SnapshotWithPendingEdits() ?? Presentation;

    public async Task WriteSnapshotAsync(Stream destination, CancellationToken cancellationToken)
    {
        var bytes = await _dispatcher.InvokeAsync(() => PptxWriter.ToBytes(SnapshotForSave()), DispatcherPriority.Background, cancellationToken);
        await destination.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    public bool HasSelection => false;

    // ───────────── Asistente de IA ─────────────
    private ViewModels.SlidesAssistant? _assistant;
    private ViewModels.SlidesAssistant Assistant => _assistant ??= new ViewModels.SlidesAssistant(((SlidesView)View).ViewModel);
    public bool HasTextSelection => Assistant.HasTextSelection;
    public bool CanReplaceSelection => Assistant.CanReplaceSelection;
    public string GetSelectedText() => Assistant.GetSelectedText();
    public string GetDocumentText(int maxChars) => Assistant.GetDocumentText(maxChars);
    public void InsertText(string text) => Assistant.InsertText(text);
    public void ReplaceSelection(string text) => Assistant.ReplaceSelection(text);
    public int ApplyCorrections(IReadOnlyList<TextCorrection> corrections, bool selectionOnly) => Assistant.ApplyCorrections(corrections, selectionOnly);
    public IReadOnlyList<string> GetTranslationSegments(bool selectionOnly) => Assistant.GetTranslationSegments(selectionOnly);
    public void ApplyTranslation(IReadOnlyList<string> translated, bool selectionOnly) => Assistant.ApplyTranslation(translated, selectionOnly);
    public string CurrentSlideText => Assistant.CurrentSlideText;
    public void SetCurrentSlideNotes(string notes) => Assistant.SetCurrentSlideNotes(notes);
    public void AddSlides(IReadOnlyList<OutlineSlide> slides) => Assistant.AddSlides(slides);

    public async Task<byte[]> ExportPdfAsync(PdfExportOptions options, CancellationToken cancellationToken) =>
        await _dispatcher.InvokeAsync(() =>
        {
            _view?.ViewModel.CommitPendingEdits();
            return Rendering.SlidesPdfExport.Export(Presentation, options, DisplayName);
        }, DispatcherPriority.Normal, cancellationToken);

    public async Task SaveToAsync(string path, CancellationToken cancellationToken)
    {
        var extension = Path.GetExtension(path).ToLowerInvariant();
        long stamp = 0;
        var bytes = await _dispatcher.InvokeAsync(() =>
        {
            _view?.ViewModel.CommitPendingEdits();
            stamp = ChangeStamp;
            return PptxWriter.ToBytes(Presentation, asTemplate: extension == ".potx");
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
}

/// <summary>Registro de NovaSlides en la suite.</summary>
public sealed class SlidesModule : IDocumentModule
{
    private readonly SlidesServices _services;

    public SlidesModule(SlidesServices services) => _services = services;

    public ModuleDescriptor Descriptor => KnownModules.Slides;

    public IDocumentTab CreateNew(TemplateInfo? template)
    {
        if (template?.FilePath is { } file)
            return new SlidesDocument(PptxReader.Read(File.ReadAllBytes(file)), null, _services, true, template.Name);
        if (template is not null)
            return new SlidesDocument(SlidesTemplates.Create(template.Id), null, _services, true, template.Name);
        return new SlidesDocument(Presentation.CreateBlank(), null, _services);
    }

    public async Task<IDocumentTab> OpenAsync(string path, CancellationToken cancellationToken)
    {
        var bytes = await File.ReadAllBytesAsync(path, cancellationToken);
        var openDocument = Path.GetExtension(path).ToLowerInvariant() is ".odp" or ".otp";
        var presentation = await Task.Run(() => openDocument ? OdpReader.Read(bytes) : PptxReader.Read(bytes), cancellationToken);
        if (Path.GetExtension(path).Equals(".potx", StringComparison.OrdinalIgnoreCase))
            return new SlidesDocument(presentation, null, _services, true, Path.GetFileNameWithoutExtension(path));
        return new SlidesDocument(presentation, path, _services);
    }

    public async Task<IDocumentTab> OpenRecoveredAsync(string snapshotPath, string? originalPath, string displayName, CancellationToken cancellationToken)
    {
        var bytes = await File.ReadAllBytesAsync(snapshotPath, cancellationToken);
        return new SlidesDocument(PptxReader.Read(bytes), originalPath, _services, true, displayName);
    }
}
