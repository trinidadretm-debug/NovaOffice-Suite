using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using NovaOffice.Core.Data;
using NovaOffice.Core.Modules;
using NovaOffice.Core.Storage;
using NovaOffice.Core.Undo;
using NovaOffice.Pdf.Engine.Editing;
using NovaOffice.Pdf.Engine.Pdfium;
using NovaOffice.Pdf.Views;
using NovaOffice.Proofing;
using NovaOffice.UI.Dialogs;

namespace NovaOffice.Pdf;

/// <summary>Dependencias que NovaPDF recibe del shell.</summary>
public sealed class PdfServices
{
    public required ProofingService Proofing { get; init; }
    public required Func<AppSettings> Settings { get; init; }
    public required Action<AppSettings> SaveSettings { get; init; }

    /// <summary>Convierte un documento de la suite (.docx, .xlsx, .pptx…) en PDF usando su módulo.</summary>
    public Func<string, Task<byte[]>>? ConvertSuiteFile { get; init; }

    /// <summary>Abre un archivo en la suite (por ejemplo, el .docx resultante de una conversión).</summary>
    public Func<string, Task>? OpenInSuite { get; init; }
}

/// <summary>
/// Deshacer: cada cambio guarda el estado del PDF antes y después (el PDF es inmutable entre cambios).
/// Los estados antiguos se pasan a disco para que muchas ediciones de un PDF grande no agoten la memoria.
/// </summary>
internal sealed class PdfChange(string description, PdfDocument document, PdfSnapshot before, PdfSnapshot after) : IUndoableAction
{
    public string Description { get; } = description;
    public void Undo() => document.Restore(before);
    public void Redo() => document.Restore(after);
}

/// <summary>PDF abierto en una pestaña. El estado es el archivo completo en memoria; PDFium lo dibuja.</summary>
public sealed class PdfDocument : IDocumentTab, IDisposable, IAssistantTarget, IPdfAssistantTarget
{
    private static int _untitledCounter;
    private readonly Dispatcher _dispatcher = Dispatcher.CurrentDispatcher;
    private readonly string _untitledName;
    private string? _displayOverride;
    private PdfView? _view;
    private bool _signatureWarningShown;

    public PdfDocument(byte[] bytes, string? filePath, PdfServices services, bool startDirty = false, string? displayName = null,
        string? password = null, bool readOnly = false, PdfProtection? protection = null, byte[]? originalFile = null)
    {
        Bytes = bytes;
        FilePath = filePath;
        Services = services;
        IsDirty = startDirty;
        ChangeStamp = startDirty ? 1 : 0;
        Protection = protection ?? (password is null ? null : new PdfProtection(password, password, true, true, true, true, true));
        if (originalFile is not null) Seal(bytes, originalFile);
        IsReadOnly = readOnly;
        _untitledName = $"PDF {Interlocked.Increment(ref _untitledCounter)}";
        _displayOverride = filePath is null ? displayName : null;
        Pdfium = PdfiumDocument.Load(bytes);
        HasSignatures = PdfSecurity.Verify(bytes).Count > 0;
        Undo.Changed += (_, _) => MarkChanged();
    }

    /// <summary>Contenido actual (sin cifrar). Se sustituye entero en cada cambio.</summary>
    public byte[] Bytes { get; private set; }

    /// <summary>Documento PDFium de los bytes actuales (para dibujar, buscar y medir).</summary>
    public PdfiumDocument Pdfium { get; private set; }

    /// <summary>
    /// Protección que se aplica al guardar: la contraseña con la que se abrió, o la elegida en
    /// «Proteger». Null = el archivo se guarda sin contraseña.
    /// </summary>
    public PdfProtection? Protection { get; set; }

    // Archivo cifrado (y quizá firmado) que corresponde exactamente a un contenido sin cifrar. Mientras el
    // contenido no cambie se guarda ese archivo tal cual: así no se pierden ni la contraseña ni la firma.
    private (byte[] Plain, byte[] File, PdfProtection? Protection)? _sealed;

    internal void Seal(byte[] plain, byte[] file) => _sealed = (plain, file, Protection);

    private byte[]? SealedFile => _sealed is { } s && Equals(s.Protection, Protection)
        && (ReferenceEquals(s.Plain, Bytes) || Bytes.AsSpan().SequenceEqual(s.Plain)) ? s.File : null;

    /// <summary>Bytes sobre los que se comprueban las firmas (el archivo cifrado, si lo está).</summary>
    public byte[] BytesForVerification => SealedFile ?? Bytes;

    /// <summary>Abierto sin la contraseña de propietario de un PDF que no permite modificaciones.</summary>
    public bool IsReadOnly { get; }

    public bool HasSignatures { get; private set; }

    public PdfServices Services { get; }
    public Guid DocumentId { get; } = Guid.NewGuid();
    public string ModuleId => KnownModules.PdfId;
    public string DisplayName => FilePath is not null ? Path.GetFileName(FilePath) : _displayOverride ?? _untitledName;
    public string? FilePath { get; private set; }
    public string SnapshotExtension => ".pdf";
    public long ChangeStamp { get; private set; }
    public bool IsDirty { get; private set; }
    public UndoRedoManager Undo { get; } = new();
    public IUndoRedo UndoRedo => Undo;
    public object View => _view ??= new PdfView(this);
    public object? StatusBarContent => ((PdfView)View).StatusBar;
    public event EventHandler? StateChanged;

    /// <summary>Se dispara cuando cambian los bytes (edición, deshacer, rehacer).</summary>
    public event EventHandler? ContentChanged;

    public void MarkChanged()
    {
        ChangeStamp++;
        if (IsDirty) return;
        IsDirty = true;
        StateChanged?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>Sustituye el contenido sin registrar deshacer (lo usan deshacer/rehacer).</summary>
    private readonly PdfUndoStore _undoStore = new();
    private PdfSnapshot? _current;

    internal void Restore(PdfSnapshot snapshot)
    {
        Restore(snapshot.Get());
        _current = snapshot;
        _undoStore.Trim(_current);
    }

    internal void Restore(byte[] bytes)
    {
        var old = Pdfium;
        Pdfium = PdfiumDocument.Load(bytes);
        Bytes = bytes;
        old.Dispose();
        HasSignatures = PdfSecurity.Verify(bytes).Count > 0;
        ContentChanged?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>
    /// Aplica un cambio como acción deshacible. Avisa (una vez) de que editar un PDF firmado invalida las firmas.
    /// </summary>
    public bool Apply(string description, Func<byte[], byte[]> change)
    {
        if (IsReadOnly)
        {
            DialogBuilder.Info(Owner, "Este PDF está protegido contra modificaciones. Ábralo con la contraseña de propietario para editarlo.", "NovaPDF");
            return false;
        }
        if (HasSignatures && !_signatureWarningShown)
        {
            if (!DialogBuilder.Confirm(Owner, "Este documento tiene firmas digitales. Si lo modifica, las firmas dejarán de ser válidas.\n\n¿Desea continuar?", "NovaPDF"))
                return false;
            _signatureWarningShown = true;
        }
        var before = Bytes;
        byte[] after;
        try
        {
            Mouse.Wait();
            after = change(before);
        }
        catch (Exception ex) when (ex is InvalidOperationException or InvalidDataException or IOException or ArgumentException or NotSupportedException or PdfPasswordException)
        {
            DialogBuilder.Error(Owner, ex.Message, "NovaPDF");
            return false;
        }
        finally
        {
            Mouse.Done();
        }
        if (ReferenceEquals(after, before)) return false;
        var beforeSnapshot = _current ?? _undoStore.Add(before);
        var afterSnapshot = _undoStore.Add(after);
        Undo.Push(new PdfChange(description, this, beforeSnapshot, afterSnapshot));
        Restore(afterSnapshot);
        return true;
    }

    /// <summary>Cambio hecho con PDFium sobre una copia del documento actual.</summary>
    public bool ApplyPdfium(string description, Action<PdfiumDocument> change) =>
        Apply(description, bytes =>
        {
            using var doc = PdfiumDocument.Load(bytes);
            change(doc);
            return doc.Save();
        });

    // ───────────── Asistente de IA ─────────────
    private ViewModels.PdfAssistant? _assistant;
    private ViewModels.PdfAssistant Assistant => _assistant ??= new ViewModels.PdfAssistant(this, ((PdfView)View).ViewModel);
    public bool HasTextSelection => Assistant.HasTextSelection;
    public bool CanReplaceSelection => false;
    public string GetSelectedText() => Assistant.GetSelectedText();
    public string GetDocumentText(int maxChars) => Assistant.GetDocumentText(maxChars);
    public void InsertText(string text) => Assistant.InsertText(text);
    public void ReplaceSelection(string text) => Assistant.ReplaceSelection(text);
    public int ApplyCorrections(IReadOnlyList<TextCorrection> corrections, bool selectionOnly) => Assistant.ApplyCorrections(corrections, selectionOnly);
    public IReadOnlyList<string> GetTranslationSegments(bool selectionOnly) => Assistant.GetTranslationSegments(selectionOnly);
    public void ApplyTranslation(IReadOnlyList<string> translated, bool selectionOnly) => Assistant.ApplyTranslation(translated, selectionOnly);
    public void AddNote(string title, string text) => Assistant.AddNote(title, text);

    internal Window? Owner => _view is null ? Application.Current?.MainWindow : Window.GetWindow(_view) ?? Application.Current?.MainWindow;

    private byte[] BytesForDisk()
    {
        if (Protection is null) return Bytes;
        if (SealedFile is { } file) return file;
        if (Protection.ReaderPasswordUnknown) AskReaderPassword();
        // Si estaba firmado y se modificó, la firma ya no valía (se avisó al editar): la contraseña se conserva.
        return PdfSecurity.Protect(Bytes, Protection);
    }

    /// <summary>
    /// El archivo se abrió con la contraseña de propietario y los lectores usan otra que no se puede deducir.
    /// Sin ella, quienes lo abrían dejarían de poder hacerlo.
    /// </summary>
    private void AskReaderPassword()
    {
        var typed = PasswordPrompt.Ask(Owner, DisplayName,
            "Este PDF tiene una contraseña de lectura distinta de la suya. Escríbala para que quienes la usan puedan seguir abriéndolo. " +
            "Si la deja vacía, el archivo sólo se abrirá con la contraseña que usted escribió.", "Guardar")
            ?? throw new IOException("No se guardó: falta la contraseña de lectura del PDF.");
        Protection = Protection! with { UserPassword = typed.Length > 0 ? typed : Protection.OwnerPassword, ReaderPasswordUnknown = false };
    }

    public async Task WriteSnapshotAsync(Stream destination, CancellationToken cancellationToken)
    {
        // La copia de recuperación se guarda sin cifrar (está en la carpeta privada del usuario).
        var bytes = await _dispatcher.InvokeAsync(() => Bytes, DispatcherPriority.Background, cancellationToken);
        await destination.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    public async Task SaveToAsync(string path, CancellationToken cancellationToken)
    {
        long stamp = 0;
        var bytes = await _dispatcher.InvokeAsync(() =>
        {
            _view?.CommitPendingEdits();
            stamp = ChangeStamp;
            return BytesForDisk();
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

    public void Dispose()
    {
        Pdfium.Dispose();
        _undoStore.Dispose();
    }
}

/// <summary>Cursor de espera durante operaciones largas.</summary>
internal static class Mouse
{
    public static void Wait() => System.Windows.Input.Mouse.OverrideCursor = System.Windows.Input.Cursors.Wait;
    public static void Done() => System.Windows.Input.Mouse.OverrideCursor = null;
}

/// <summary>Registro de NovaPDF en la suite.</summary>
public sealed class PdfModule : IDocumentModule
{
    private readonly PdfServices _services;

    public PdfModule(PdfServices services) => _services = services;

    public ModuleDescriptor Descriptor => KnownModules.Pdf;

    public IDocumentTab CreateNew(TemplateInfo? template) =>
        new PdfDocument(PdfDocumentOps.CreateBlank(), null, _services, startDirty: false);

    public async Task<IDocumentTab> OpenAsync(string path, CancellationToken cancellationToken)
    {
        var bytes = await File.ReadAllBytesAsync(path, cancellationToken);
        return Open(bytes, path, Path.GetFileName(path));
    }

    /// <summary>Abre bytes de PDF pidiendo la contraseña si hace falta.</summary>
    public IDocumentTab Open(byte[] bytes, string? path, string displayName)
    {
        string? password = null, reader = null;
        var readOnly = false;
        while (true)
        {
            try
            {
                using var probe = PdfiumDocument.Load(bytes, password);
                if (probe.IsEncrypted && !probe.CanModify)
                {
                    // El autor limita los cambios: hace falta la contraseña de propietario para editar.
                    var owner = PasswordPrompt.Ask(Application.Current?.MainWindow, displayName,
                        "El autor de este PDF no permite modificarlo. Escriba la contraseña de propietario para editarlo, o cancele para abrirlo sólo para lectura.");
                    if (owner is null) readOnly = true;
                    else
                    {
                        using var full = PdfiumDocument.Load(bytes, owner);
                        if (!full.CanModify) throw new PdfPasswordException("La contraseña de propietario no es correcta.");
                        reader = password;
                        password = owner;
                        continue;
                    }
                }
                if (!probe.IsEncrypted) return new PdfDocument(bytes, path, _services, displayName: displayName);
                return new PdfDocument(probe.Save(removeSecurity: true), path, _services, displayName: displayName, readOnly: readOnly,
                    protection: PdfProtection.FromFile(bytes, password, reader), originalFile: bytes);
            }
            catch (PdfPasswordException ex)
            {
                password = PasswordPrompt.Ask(Application.Current?.MainWindow, displayName, password is null ? "Este PDF está protegido. Escriba la contraseña para abrirlo." : ex.Message);
                if (password is null) throw new OperationCanceledException("Apertura cancelada.");
            }
        }
    }

    public async Task<IDocumentTab> OpenRecoveredAsync(string snapshotPath, string? originalPath, string displayName, CancellationToken cancellationToken)
    {
        var bytes = await File.ReadAllBytesAsync(snapshotPath, cancellationToken);
        // La copia de recuperación no está cifrada. Si el original tenía contraseña, no se guarda encima sin
        // protección: queda como documento nuevo y el usuario elige dónde guardarlo.
        if (originalPath is not null && IsProtected(originalPath)) originalPath = null;
        return new PdfDocument(bytes, originalPath, _services, startDirty: true, displayName: displayName);
    }

    private static bool IsProtected(string path)
    {
        try
        {
            using var doc = PdfiumDocument.Load(File.ReadAllBytes(path));
            return doc.IsEncrypted;
        }
        catch (PdfPasswordException) { return true; }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException) { return false; }
    }
}

/// <summary>Diálogo de contraseña (el usuario la escribe; nunca se guarda en disco).</summary>
internal static class PasswordPrompt
{
    public static string? Ask(Window? owner, string documentName, string message, string okText = "Abrir")
    {
        var b = new DialogBuilder(owner, "Contraseña — " + documentName, 440, 110);
        b.Note(message);
        var box = b.Row("Contraseña:", new PasswordBox { Padding = new Thickness(4, 3, 4, 3) });
        box.Loaded += (_, _) => box.Focus();
        return b.Show(okText: okText) ? box.Password : null;
    }
}
