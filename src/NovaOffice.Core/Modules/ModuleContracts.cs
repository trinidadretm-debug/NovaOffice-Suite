using NovaOffice.Core.Data;
using NovaOffice.Core.Recovery;
using NovaOffice.Core.Undo;

namespace NovaOffice.Core.Modules;

/// <summary>Descripción visual y técnica de una aplicación de la suite.</summary>
public sealed record ModuleDescriptor(
    string Id,
    string Name,
    string Description,
    string AccentColor,
    string NewDocumentLabel,
    string Glyph,
    IReadOnlyList<string> Extensions,
    string FileFilter,
    int DeliveryPhase);

public static class KnownModules
{
    public const string WriterId = "writer";
    public const string CalcId = "calc";
    public const string SlidesId = "slides";
    public const string PdfId = "pdf";

    // Glifos de la fuente "Segoe Fluent Icons"/"Segoe MDL2 Assets" incluida en Windows 10/11.
    public static readonly ModuleDescriptor Writer = new(WriterId, "NovaWriter", "Procesador de textos",
        "#2B579A", "Documento en blanco", "", new[] { ".docx", ".dotx", ".txt", ".rtf", ".odt" },
        "Documentos de Word (*.docx)|*.docx|Plantillas (*.dotx)|*.dotx|Texto (*.txt)|*.txt|Texto enriquecido (*.rtf)|*.rtf", 2);

    public static readonly ModuleDescriptor Calc = new(CalcId, "NovaCalc", "Hoja de cálculo",
        "#217346", "Libro en blanco", "", new[] { ".xlsx", ".xltx", ".csv", ".ods" },
        "Libros de Excel (*.xlsx)|*.xlsx|Plantillas (*.xltx)|*.xltx|CSV (*.csv)|*.csv", 3);

    public static readonly ModuleDescriptor Slides = new(SlidesId, "NovaSlides", "Presentaciones",
        "#C43E1C", "Presentación en blanco", "", new[] { ".pptx", ".potx", ".odp" },
        "Presentaciones de PowerPoint (*.pptx)|*.pptx|Plantillas (*.potx)|*.potx", 4);

    public static readonly ModuleDescriptor Pdf = new(PdfId, "NovaPDF", "Editor de PDF",
        "#B4123A", "PDF en blanco", "", new[] { ".pdf" },
        "Documentos PDF (*.pdf)|*.pdf", 5);

    public static readonly IReadOnlyList<ModuleDescriptor> All = new[] { Writer, Calc, Slides, Pdf };

    public static ModuleDescriptor? Find(string id) => All.FirstOrDefault(m => m.Id == id);

    public static ModuleDescriptor? FindByExtension(string extension) =>
        All.FirstOrDefault(m => m.Extensions.Contains(extension, StringComparer.OrdinalIgnoreCase));

    public static string AllSupportedFilter =>
        "Todos los documentos compatibles|" + string.Join(';', All.SelectMany(m => m.Extensions).Select(e => "*" + e))
        + "|" + string.Join('|', All.Select(m => m.FileFilter)) + "|OpenDocument de LibreOffice (*.odt, *.ods, *.odp)|*.odt;*.ods;*.odp";
}

/// <summary>
/// Un documento abierto en una pestaña. Cada módulo lo implementa; el shell se encarga
/// del autoguardado, el historial de versiones y los recientes de forma uniforme.
/// </summary>
public interface IDocumentTab : IRecoverableDocument
{
    bool IsDirty { get; }

    /// <summary>Contenido visual (un control WPF) que el shell coloca dentro de la pestaña.</summary>
    object View { get; }

    IUndoRedo UndoRedo { get; }

    /// <summary>
    /// Contenido opcional (control WPF) que el shell muestra a la derecha de su barra de estado
    /// cuando esta pestaña está activa: contador de palabras, idioma, zoom…
    /// </summary>
    object? StatusBarContent { get; }

    /// <summary>Se dispara cuando cambia el título, la ruta o el estado de "sin guardar".</summary>
    event EventHandler? StateChanged;

    /// <summary>Guarda en <paramref name="path"/>. Las implementaciones deben usar AtomicFileWriter.</summary>
    Task SaveToAsync(string path, CancellationToken cancellationToken);
}

public interface IDocumentModule
{
    ModuleDescriptor Descriptor { get; }

    IDocumentTab CreateNew(TemplateInfo? template);

    Task<IDocumentTab> OpenAsync(string path, CancellationToken cancellationToken);

    /// <summary>
    /// Abre una instantánea de recuperación. El documento resultante queda marcado como
    /// "sin guardar" y conserva la ruta original para que Ctrl+S lo devuelva a su sitio.
    /// </summary>
    Task<IDocumentTab> OpenRecoveredAsync(string snapshotPath, string? originalPath, string displayName,
        CancellationToken cancellationToken);
}

/// <summary>Registro de las aplicaciones instaladas en esta compilación.</summary>
public sealed class ModuleRegistry
{
    private readonly Dictionary<string, IDocumentModule> _modules = new(StringComparer.OrdinalIgnoreCase);

    public void Register(IDocumentModule module) => _modules[module.Descriptor.Id] = module;

    public IDocumentModule? Get(string moduleId) => _modules.GetValueOrDefault(moduleId);

    public bool IsAvailable(string moduleId) => _modules.ContainsKey(moduleId);

    public IDocumentModule? FindForFile(string path)
    {
        var descriptor = KnownModules.FindByExtension(Path.GetExtension(path));
        return descriptor is null ? null : Get(descriptor.Id);
    }

    public IReadOnlyCollection<IDocumentModule> Modules => _modules.Values;
}
