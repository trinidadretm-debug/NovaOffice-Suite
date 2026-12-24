using System.Windows.Threading;
using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.IO;
using NovaOffice.Calc.Views;
using NovaOffice.Core.Data;
using NovaOffice.Core.Modules;
using NovaOffice.Core.Storage;
using NovaOffice.Core.Undo;
using NovaOffice.Proofing;

namespace NovaOffice.Calc;

/// <summary>Dependencias que NovaCalc recibe del shell.</summary>
public sealed class CalcServices
{
    public required ProofingService Proofing { get; init; }
    public required Func<AppSettings> Settings { get; init; }
    public required Action<AppSettings> SaveSettings { get; init; }
}

/// <summary>Deshacer un cambio en un rango de celdas (guarda el antes y el después).</summary>
internal sealed class RangeChange : IUndoableAction
{
    private readonly Workbook _wb;
    private readonly Worksheet _sheet;
    private readonly Dictionary<long, Cell?> _before;
    private readonly Dictionary<long, Cell?> _after;
    private readonly Action _refresh;

    public RangeChange(string description, Workbook wb, Worksheet sheet, Dictionary<long, Cell?> before, Dictionary<long, Cell?> after, Action refresh)
    {
        Description = description;
        _wb = wb;
        _sheet = sheet;
        _before = before;
        _after = after;
        _refresh = refresh;
    }

    public string Description { get; }
    public void Undo() => Apply(_before);
    public void Redo() => Apply(_after);

    private void Apply(Dictionary<long, Cell?> state)
    {
        foreach (var (key, cell) in state) _sheet.Set(CellRef.FromKey(key), cell?.Clone());
        _wb.Engine.RecalculateAll();
        _refresh();
    }

    public static Dictionary<long, Cell?> Capture(Worksheet sheet, IEnumerable<CellRef> cells) =>
        cells.Distinct().ToDictionary(c => c.Key, c => sheet.Get(c)?.Clone());
}

/// <summary>Deshacer cambios estructurales (filas, hojas, ordenar, gráficos…): guarda copia de todo el libro.</summary>
internal sealed class WorkbookChange : IUndoableAction
{
    private readonly Workbook _wb;
    private readonly (List<(Worksheet Instance, Worksheet Copy)> Sheets, List<PivotDefinition> Pivots) _before;
    private readonly (List<(Worksheet Instance, Worksheet Copy)> Sheets, List<PivotDefinition> Pivots) _after;
    private readonly Action _refresh;

    public WorkbookChange(string description, Workbook wb, (List<(Worksheet, Worksheet)>, List<PivotDefinition>) before, Action refresh)
    {
        Description = description;
        _wb = wb;
        _before = before;
        _after = Capture(wb);
        _refresh = refresh;
    }

    public string Description { get; }
    public void Undo() => Apply(_before);
    public void Redo() => Apply(_after);

    public static (List<(Worksheet, Worksheet)>, List<PivotDefinition>) Capture(Workbook wb) =>
        (wb.Sheets.Select(s => (s, s.Clone())).ToList(), wb.Pivots.ToList());

    private void Apply((List<(Worksheet Instance, Worksheet Copy)> Sheets, List<PivotDefinition> Pivots) state)
    {
        _wb.Sheets.Clear();
        foreach (var (instance, copy) in state.Sheets)
        {
            instance.RestoreFrom(copy);
            _wb.Sheets.Add(instance);
        }
        _wb.Pivots.Clear();
        _wb.Pivots.AddRange(state.Pivots);
        _wb.Engine.RecalculateAll();
        _refresh();
    }
}

/// <summary>Libro de NovaCalc abierto en una pestaña.</summary>
public sealed class CalcDocument : IDocumentTab, IPdfExportable, IAssistantTarget, IFormulaAssistantTarget
{
    private static int _untitledCounter;
    private readonly Dispatcher _dispatcher = Dispatcher.CurrentDispatcher;
    private readonly string _untitledName;
    private CalcView? _view;
    private string? _displayOverride;

    public CalcDocument(Workbook workbook, string? filePath, CalcServices services, bool startDirty = false, string? displayName = null)
    {
        Workbook = workbook;
        FilePath = filePath;
        Services = services;
        IsDirty = startDirty;
        ChangeStamp = startDirty ? 1 : 0;
        _untitledName = $"Libro {Interlocked.Increment(ref _untitledCounter)}";
        _displayOverride = filePath is null ? displayName : null;
        Undo.Changed += (_, _) => MarkChanged();
    }

    public Workbook Workbook { get; }
    public CalcServices Services { get; }
    public Guid DocumentId { get; } = Guid.NewGuid();
    public string ModuleId => KnownModules.CalcId;
    public string DisplayName => FilePath is not null ? Path.GetFileName(FilePath) : _displayOverride ?? _untitledName;
    public string? FilePath { get; private set; }
    public string SnapshotExtension => ".xlsx";
    public long ChangeStamp { get; private set; }
    public bool IsDirty { get; private set; }
    public UndoRedoManager Undo { get; } = new();
    public IUndoRedo UndoRedo => Undo;
    public object View => _view ??= new CalcView(this);
    public object? StatusBarContent => ((CalcView)View).StatusBar;
    public event EventHandler? StateChanged;

    public void MarkChanged()
    {
        ChangeStamp++;
        if (IsDirty) return;
        IsDirty = true;
        StateChanged?.Invoke(this, EventArgs.Empty);
    }

    public async Task WriteSnapshotAsync(Stream destination, CancellationToken cancellationToken)
    {
        var bytes = await _dispatcher.InvokeAsync(() => XlsxWriter.ToBytes(Workbook), DispatcherPriority.Background, cancellationToken);
        await destination.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
    }

    public async Task SaveToAsync(string path, CancellationToken cancellationToken)
    {
        var extension = Path.GetExtension(path).ToLowerInvariant();
        long stamp = 0;
        var bytes = await _dispatcher.InvokeAsync(() =>
        {
            _view?.CommitPendingEdit();
            stamp = ChangeStamp;
            return extension switch
            {
                ".csv" => Csv.Export(_view?.ViewModel.ActiveSheet ?? Workbook.Sheets[0]),
                ".xltx" => XlsxWriter.ToBytes(Workbook, asTemplate: true),
                _ => XlsxWriter.ToBytes(Workbook),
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

    public bool HasSelection => _view?.ViewModel.Grid.Selection is { IsSingleCell: false };

    // ───────────── Asistente de IA ─────────────
    private CalcAssistant? _assistant;
    private CalcAssistant Assistant => _assistant ??= new CalcAssistant(((CalcView)View).ViewModel);
    public bool HasTextSelection => Assistant.HasTextSelection;
    public bool CanReplaceSelection => true;
    public string GetSelectedText() => Assistant.GetSelectedText();
    public string GetDocumentText(int maxChars) => Assistant.GetDocumentText(maxChars);
    public void InsertText(string text) => Assistant.InsertText(text);
    public void ReplaceSelection(string text) => Assistant.ReplaceSelection(text);
    public int ApplyCorrections(IReadOnlyList<TextCorrection> corrections, bool selectionOnly) => Assistant.ApplyCorrections(corrections, selectionOnly);
    public IReadOnlyList<string> GetTranslationSegments(bool selectionOnly) => Assistant.GetTranslationSegments(selectionOnly);
    public void ApplyTranslation(IReadOnlyList<string> translated, bool selectionOnly) => Assistant.ApplyTranslation(translated, selectionOnly);
    public string ActiveCellAddress => Assistant.ActiveCellAddress;
    public string? ActiveCellFormula => Assistant.ActiveCellFormula;
    public string DescribeSheet(int maxRows) => Assistant.DescribeSheet(maxRows);
    public string SelectionAsTable(int maxRows) => Assistant.SelectionAsTable(maxRows);
    public void SetActiveCellFormula(string formula) => Assistant.SetActiveCellFormula(formula);

    public async Task<byte[]> ExportPdfAsync(PdfExportOptions options, CancellationToken cancellationToken) =>
        await _dispatcher.InvokeAsync(() =>
        {
            _view?.CommitPendingEdit();
            var active = _view?.ViewModel.ActiveSheet ?? Workbook.Sheets[0];
            return CalcPdfExport.Export(Workbook, active, _view?.ViewModel.Grid.Selection, options, DisplayName);
        }, DispatcherPriority.Normal, cancellationToken);

    public static Workbook Load(byte[] bytes, string extension) => extension.ToLowerInvariant() switch
    {
        ".csv" => Csv.Import(bytes),
        _ => XlsxReader.Read(bytes),
    };
}

/// <summary>Registro de NovaCalc en la suite.</summary>
public sealed class CalcModule : IDocumentModule
{
    private readonly CalcServices _services;

    public CalcModule(CalcServices services) => _services = services;

    public ModuleDescriptor Descriptor => KnownModules.Calc;

    public IDocumentTab CreateNew(TemplateInfo? template)
    {
        if (template?.FilePath is { } file)
            return new CalcDocument(CalcDocument.Load(File.ReadAllBytes(file), Path.GetExtension(file)), null, _services, true, template.Name);
        if (template is not null)
            return new CalcDocument(CalcTemplates.Create(template.Id), null, _services, true, template.Name);
        return new CalcDocument(Workbook.CreateBlank(), null, _services);
    }

    public async Task<IDocumentTab> OpenAsync(string path, CancellationToken cancellationToken)
    {
        var bytes = await File.ReadAllBytesAsync(path, cancellationToken);
        var extension = Path.GetExtension(path);
        // Fuera del hilo de la interfaz: un libro grande no congela la ventana mientras se abre.
        var wb = await Task.Run(() => CalcDocument.Load(bytes, extension), cancellationToken);
        if (extension.Equals(".xltx", StringComparison.OrdinalIgnoreCase))
            return new CalcDocument(wb, null, _services, true, Path.GetFileNameWithoutExtension(path));
        return new CalcDocument(wb, path, _services);
    }

    public async Task<IDocumentTab> OpenRecoveredAsync(string snapshotPath, string? originalPath, string displayName, CancellationToken cancellationToken)
    {
        var bytes = await File.ReadAllBytesAsync(snapshotPath, cancellationToken);
        return new CalcDocument(XlsxReader.Read(bytes), originalPath, _services, true, displayName);
    }
}
