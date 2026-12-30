using System.Collections.ObjectModel;
using System.Globalization;
using System.Text;
using System.Windows;
using System.Windows.Media;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Microsoft.Win32;
using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.Formulas;
using NovaOffice.Calc.Engine.IO;
using NovaOffice.Calc.Views;
using NovaOffice.UI.Dialogs;

namespace NovaOffice.Calc.ViewModels;

public sealed record ColorChoice(string Name, string? Hex)
{
    public Brush Brush => Hex is null ? Brushes.Transparent : SheetGrid.BrushFor(Hex);
}

public sealed partial class SheetTab : ObservableObject
{
    public SheetTab(Worksheet sheet) => Sheet = sheet;
    public Worksheet Sheet { get; }
    public string Name => Sheet.Name;
    [ObservableProperty] private bool _isActive;
    public void Refresh() => OnPropertyChanged(nameof(Name));
}

/// <summary>Estado y comandos de NovaCalc. Toda modificación pasa por <see cref="Change"/> para poder deshacerla.</summary>
public sealed partial class CalcViewModel : ObservableObject
{
    private readonly CalcDocument _document;
    private SheetOps.Clip? _clip;
    private Worksheet? _clipSheet;
    private string? _clipText;
    private CellStyle? _formatPainter;

    public CalcViewModel(CalcDocument document, SheetGrid grid)
    {
        _document = document;
        Grid = grid;
        grid.Workbook = Workbook;
        grid.Proofing = document.Services.Proofing;
        foreach (var s in Workbook.Sheets) Sheets.Add(new SheetTab(s));
        ActivateSheet(Workbook.Sheets[0]);
        grid.SelectionChanged += (_, _) => OnSelectionChanged();
        document.Services.Proofing.RulesChanged += (_, _) => Application.Current?.Dispatcher.BeginInvoke(grid.Refresh);
    }

    public SheetGrid Grid { get; }
    public Workbook Workbook => _document.Workbook;
    public Worksheet ActiveSheet { get; private set; } = null!;
    public ObservableCollection<SheetTab> Sheets { get; } = new();

    /// <summary>Se dispara cuando cambian los gráficos o la hoja activa (la vista redibuja la capa de gráficos).</summary>
    public event EventHandler? ChartsChanged;

    public static IReadOnlyList<string> FontFamilies { get; } =
        Fonts.SystemFontFamilies.Select(f => f.Source).OrderBy(n => n, StringComparer.CurrentCultureIgnoreCase).ToList();

    public static IReadOnlyList<string> FontSizes { get; } = new[] { "8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "36", "48" };

    public static IReadOnlyList<ColorChoice> Colors { get; } = new[]
    {
        new ColorChoice("Sin color", null), new ColorChoice("Negro", "#000000"), new ColorChoice("Blanco", "#FFFFFF"), new ColorChoice("Gris", "#808080"),
        new ColorChoice("Rojo", "#C00000"), new ColorChoice("Naranja", "#ED7D31"), new ColorChoice("Amarillo", "#FFC000"), new ColorChoice("Amarillo claro", "#FFF2CC"),
        new ColorChoice("Verde", "#00B050"), new ColorChoice("Verde claro", "#E2EFDA"), new ColorChoice("Verde NovaCalc", "#217346"),
        new ColorChoice("Azul", "#0070C0"), new ColorChoice("Azul claro", "#DDEBF7"), new ColorChoice("Morado", "#7030A0"),
    };

    public static IReadOnlyList<(string Name, string Code)> NumberFormats => NumberFormatter.Presets;

    // ─────────────────────────────── Estado de la selección ───────────────────────────────

    [ObservableProperty] private string _nameBox = "A1";
    [ObservableProperty] private string _formulaText = "";
    [ObservableProperty] private string? _selectedFont = "Calibri";
    [ObservableProperty] private string? _selectedFontSize = "11";
    [ObservableProperty] private bool _isBold;
    [ObservableProperty] private bool _isItalic;
    [ObservableProperty] private bool _isUnderline;
    [ObservableProperty] private bool _isWrap;
    [ObservableProperty] private HAlign _hAlign;
    [ObservableProperty] private string _statusSummary = "";
    [ObservableProperty] private bool _showFormulas;
    [ObservableProperty] private bool _isFormatPainterActive;
    private bool _syncing;

    public bool AlignLeft => HAlign == HAlign.Left;
    public bool AlignCenter => HAlign == HAlign.Center;
    public bool AlignRight => HAlign == HAlign.Right;
    public bool HasFreeze => ActiveSheet.FreezeRows > 0 || ActiveSheet.FreezeCols > 0;
    public bool HasFilter => ActiveSheet.Filter is not null;
    public bool ShowGridLines
    {
        get => ActiveSheet.ShowGridLines;
        set => Change("Líneas de cuadrícula", null, () => ActiveSheet.ShowGridLines = value);
    }

    public string ZoomText => $"{Math.Round(Grid.Zoom * 100)} %";

    partial void OnHAlignChanged(HAlign value)
    {
        OnPropertyChanged(nameof(AlignLeft));
        OnPropertyChanged(nameof(AlignCenter));
        OnPropertyChanged(nameof(AlignRight));
    }

    partial void OnSelectedFontChanged(string? value)
    {
        if (!_syncing && !string.IsNullOrWhiteSpace(value)) ApplyStyle("Fuente", s => s with { FontFamily = value });
    }

    partial void OnSelectedFontSizeChanged(string? value)
    {
        if (!_syncing && double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var size) && size is > 0 and < 410)
            ApplyStyle("Tamaño de fuente", s => s with { FontSize = size });
    }

    partial void OnShowFormulasChanged(bool value)
    {
        Grid.ShowFormulas = value;
        Grid.InvalidateVisual();
    }

    private void OnSelectionChanged()
    {
        if (_formatPainter is { } painter)
        {
            _formatPainter = null;
            IsFormatPainterActive = false;
            ApplyStyle("Copiar formato", _ => painter);
        }

        var sel = Grid.Selection;
        NameBox = sel.IsSingleCell || IsWholeSheet(sel) ? Grid.Active.ToString() : sel.Rows > 1000000 || sel.Cols > 10000 ? Grid.Active.ToString() : sel.ToString();
        var cell = ActiveSheet.Get(Grid.Active);
        FormulaText = CalcEngine.EditText(cell);
        var style = cell?.Style ?? CellStyle.Default;
        _syncing = true;
        try
        {
            SelectedFont = style.FontFamily;
            SelectedFontSize = style.FontSize.ToString(CultureInfo.InvariantCulture);
            IsBold = style.Bold;
            IsItalic = style.Italic;
            IsUnderline = style.Underline;
            IsWrap = style.Wrap;
            HAlign = style.HAlign;
        }
        finally
        {
            _syncing = false;
        }
        UpdateSummary();
    }

    private static bool IsWholeSheet(RangeRef r) => r.Rows == CellRef.MaxRows && r.Cols == CellRef.MaxCols;

    /// <summary>Suma, promedio y recuento de la selección (barra de estado).</summary>
    public void UpdateSummary()
    {
        var sel = Grid.Selection;
        if (sel.IsSingleCell) { StatusSummary = ""; return; }
        var used = ActiveSheet.UsedRange;
        if (used is null) { StatusSummary = ""; return; }
        var r = new RangeRef(Math.Max(sel.Row1, used.Value.Row1), Math.Max(sel.Col1, used.Value.Col1), Math.Min(sel.Row2, used.Value.Row2), Math.Min(sel.Col2, used.Value.Col2));
        if (r.Row1 > r.Row2 || r.Col1 > r.Col2) { StatusSummary = ""; return; }
        var values = ActiveSheet.Cells.Where(kv => r.Contains(kv.Key) && kv.Value.Value is not null).Select(kv => kv.Value.Value).ToList();
        var numbers = values.OfType<double>().ToList();
        StatusSummary = numbers.Count == 0
            ? $"Recuento: {values.Count:N0}"
            : $"Promedio: {numbers.Average():#,##0.##}   Recuento: {values.Count:N0}   Suma: {numbers.Sum():#,##0.##}";
    }

    public void RefreshZoom() => OnPropertyChanged(nameof(ZoomText));

    // ─────────────────────────────── Infraestructura de cambios ───────────────────────────────

    /// <summary>
    /// Ejecuta un cambio registrándolo para deshacer. Con <paramref name="cells"/> se guardan sólo esas celdas;
    /// sin ellas, una copia del libro completo (cambios estructurales).
    /// </summary>
    /// <remarks>
    /// Con la hoja protegida sólo se aceptan cambios en celdas desbloqueadas; <paramref name="wholeBook"/> marca los
    /// cambios que no tocan el contenido de la hoja activa. Devuelve false si se rechazó.
    /// </remarks>
    public bool Change(string description, IEnumerable<CellRef>? cells, Action action, bool wholeBook = false)
    {
        var sheet = ActiveSheet;
        var list = cells?.ToList();
        if (sheet.IsProtected && !wholeBook && (list is null || list.Any(c => !sheet.CanEdit(c))))
        {
            DialogBuilder.Info(Owner, "La hoja está protegida. Para cambiarla use Revisar › Desproteger hoja.", "NovaCalc");
            return false;
        }
        if (list is not null)
        {
            var before = RangeChange.Capture(sheet, list);
            action();
            var after = RangeChange.Capture(sheet, list);
            _document.Undo.Push(new RangeChange(description, Workbook, sheet, before, after, AfterUndo));
        }
        else
        {
            var before = WorkbookChange.Capture(Workbook);
            action();
            _document.Undo.Push(new WorkbookChange(description, Workbook, before, AfterUndo));
        }
        Refresh();
        return true;
    }

    private void AfterUndo()
    {
        SyncSheets();
        if (!Workbook.Sheets.Contains(ActiveSheet)) ActivateSheet(Workbook.Sheets[0]);
        Refresh();
    }

    public void Refresh()
    {
        Grid.RebuildAxes();
        Grid.Refresh();
        OnSelectionChanged();
        OnPropertyChanged(nameof(HasFreeze));
        OnPropertyChanged(nameof(HasFilter));
        OnPropertyChanged(nameof(IsSheetProtected));
        OnPropertyChanged(nameof(ProtectLabel));
        OnPropertyChanged(nameof(ShowGridLines));
        ChartsChanged?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>Celdas de la selección limitadas al área usada (para no recorrer un millón de filas).</summary>
    private IEnumerable<CellRef> SelectedCells(int extraRows = 0, int extraCols = 0)
    {
        var sel = Grid.Selection;
        var used = ActiveSheet.UsedRange ?? RangeRef.Single(Grid.Active);
        var r2 = Math.Min(sel.Row2, Math.Max(used.Row2, Grid.Active.Row) + extraRows);
        var c2 = Math.Min(sel.Col2, Math.Max(used.Col2, Grid.Active.Col) + extraCols);
        if (sel.Count <= 200_000) return sel.Cells();
        return new RangeRef(sel.Row1, sel.Col1, Math.Max(sel.Row1, r2), Math.Max(sel.Col1, c2)).Cells();
    }

    private void ApplyStyle(string description, Func<CellStyle, CellStyle> change)
    {
        var cells = SelectedCells().ToList();
        Change(description, cells, () =>
        {
            foreach (var c in cells)
            {
                var cell = ActiveSheet.GetOrCreate(c);
                cell.Style = change(cell.Style);
                ActiveSheet.Set(c, cell);
            }
        });
    }

    private static Window? Owner => Application.Current?.MainWindow;

    // ─────────────────────────────── Hojas ───────────────────────────────

    public void ActivateSheet(Worksheet sheet)
    {
        ActiveSheet = sheet;
        foreach (var t in Sheets) t.IsActive = t.Sheet == sheet;
        Grid.SetSheet(sheet);
        OnPropertyChanged(nameof(ActiveSheet));
        Refresh();
    }

    private void SyncSheets()
    {
        Sheets.Clear();
        foreach (var s in Workbook.Sheets) Sheets.Add(new SheetTab(s) { IsActive = s == ActiveSheet });
    }

    [RelayCommand] private void SelectSheet(SheetTab tab) => ActivateSheet(tab.Sheet);

    [RelayCommand]
    private void AddSheet()
    {
        Worksheet? added = null;
        Change("Nueva hoja", null, () =>
        {
            added = new Worksheet(Workbook.NextSheetName());
            Workbook.Sheets.Insert(Workbook.Sheets.IndexOf(ActiveSheet) + 1, added);
        }, wholeBook: true);
        SyncSheets();
        ActivateSheet(added!);
    }

    [RelayCommand]
    private void RenameSheet(SheetTab? tab)
    {
        var sheet = tab?.Sheet ?? ActiveSheet;
        var name = DialogBuilder.Prompt(Owner, "Cambiar nombre de hoja", "Nombre:", sheet.Name);
        if (name is null || name == sheet.Name) return;
        if (Workbook.ValidateSheetName(name, sheet) is { } error) { DialogBuilder.Error(Owner, error); return; }
        Change("Cambiar nombre de hoja", null, () => SheetOps.RenameSheet(Workbook, sheet, name.Trim()), wholeBook: true);
        SyncSheets();
    }

    [RelayCommand]
    private void DeleteSheet(SheetTab? tab)
    {
        var sheet = tab?.Sheet ?? ActiveSheet;
        if (Workbook.Sheets.Count == 1) { DialogBuilder.Info(Owner, "El libro debe tener al menos una hoja."); return; }
        if (!DialogBuilder.Confirm(Owner, $"¿Eliminar la hoja «{sheet.Name}»? Puede deshacerlo con Ctrl+Z.")) return;
        var index = Workbook.Sheets.IndexOf(sheet);
        Change("Eliminar hoja", null, () => SheetOps.DeleteSheet(Workbook, sheet), wholeBook: true);
        SyncSheets();
        ActivateSheet(Workbook.Sheets[Math.Clamp(index - 1, 0, Workbook.Sheets.Count - 1)]);
    }

    [RelayCommand]
    private void MoveSheet(string direction)
    {
        var index = Workbook.Sheets.IndexOf(ActiveSheet);
        var target = direction == "left" ? index - 1 : index + 1;
        if (target < 0 || target >= Workbook.Sheets.Count) return;
        Change("Mover hoja", null, () =>
        {
            Workbook.Sheets.RemoveAt(index);
            Workbook.Sheets.Insert(target, ActiveSheet);
        }, wholeBook: true);
        SyncSheets();
    }

    [RelayCommand]
    private void DuplicateSheet()
    {
        Worksheet? copy = null;
        Change("Duplicar hoja", null, () =>
        {
            copy = ActiveSheet.Clone();
            var n = 2;
            while (Workbook.FindSheet($"{ActiveSheet.Name} ({n})") is not null) n++;
            copy.Name = $"{ActiveSheet.Name} ({n})";
            Workbook.Sheets.Insert(Workbook.Sheets.IndexOf(ActiveSheet) + 1, copy);
            Workbook.Engine.RecalculateAll();
        }, wholeBook: true);
        SyncSheets();
        ActivateSheet(copy!);
    }

    // ─────────────────────────────── Edición de celdas ───────────────────────────────

    /// <summary>Confirma lo escrito en una celda. Devuelve un mensaje de error (la edición sigue abierta) o null.</summary>
    public string? Commit(CellRef cell, string text)
    {
        if (SheetOps.ValidationAt(ActiveSheet, cell) is { } dv && !text.StartsWith('='))
        {
            var parsed = ActiveSheet.Get(cell)?.Style.NumberFormat == "@" ? text : InputParser.Parse(text, out _);
            if (!SheetOps.IsValid(Workbook, ActiveSheet, dv, parsed)) return dv.ErrorMessage;
        }
        var original = CalcEngine.EditText(ActiveSheet.Get(cell));
        if (original == text) return null;
        // Se comprueba antes de cambiar nada: un error no deja rastro en deshacer y rehacer.
        if (text.StartsWith('=') && text.Length > 1 && Workbook.Engine.CheckFormula(ActiveSheet, text, out _) is { } error)
            return $"La fórmula tiene un error: {error}";
        Change("Escribir", new[] { cell }, () => Workbook.Engine.SetInput(ActiveSheet, cell, text));
        return null;
    }

    [RelayCommand]
    private void Clear(string? what)
    {
        var cells = SelectedCells().ToList();
        Change("Borrar", cells, () =>
        {
            foreach (var c in cells)
            {
                var cell = ActiveSheet.Get(c);
                if (cell is null) continue;
                switch (what)
                {
                    case "formats": cell.Style = CellStyle.Default; ActiveSheet.Set(c, cell); break;
                    case "all": ActiveSheet.Remove(c); break;
                    default: Workbook.Engine.SetInput(ActiveSheet, c, null); break;
                }
            }
            Workbook.Engine.RecalculateAll();
        });
    }

    // ─────────────────────────────── Portapapeles ───────────────────────────────

    [RelayCommand]
    private void Copy(string? mode)
    {
        var range = ClampToUsed(Grid.Selection);
        _clip = SheetOps.Copy(ActiveSheet, range, cut: mode == "cut");
        _clipSheet = ActiveSheet;
        _clipText = ToTsv(range);
        try { Clipboard.SetText(_clipText); }
        catch (System.Runtime.InteropServices.COMException) { /* portapapeles ocupado por otra aplicación */ }
        Grid.CopySource = range;
        Grid.InvalidateVisual();
    }

    private RangeRef ClampToUsed(RangeRef sel)
    {
        if (sel.Count <= 1_000_000) return sel;
        var used = ActiveSheet.UsedRange ?? RangeRef.Single(Grid.Active);
        return new RangeRef(sel.Row1, sel.Col1, Math.Min(sel.Row2, used.Row2), Math.Min(sel.Col2, used.Col2));
    }

    private string ToTsv(RangeRef range)
    {
        var sb = new StringBuilder();
        for (var r = range.Row1; r <= range.Row2; r++)
        {
            for (var c = range.Col1; c <= range.Col2; c++)
            {
                if (c > range.Col1) sb.Append('\t');
                sb.Append(SheetOps.DisplayText(ActiveSheet, new CellRef(r, c)).Replace("\t", " ").Replace("\r\n", " ").Replace('\n', ' '));
            }
            sb.Append("\r\n");
        }
        return sb.ToString();
    }

    [RelayCommand]
    private void Paste(string? mode)
    {
        string? systemText = null;
        try { systemText = Clipboard.ContainsText() ? Clipboard.GetText() : null; }
        catch (System.Runtime.InteropServices.COMException) { }

        var pasteMode = mode switch { "values" => SheetOps.PasteMode.Values, "formats" => SheetOps.PasteMode.Formats, _ => SheetOps.PasteMode.All };
        if (_clip is not null && (systemText is null || systemText == _clipText))
        {
            var clip = _clip;
            var target = Grid.Selection.IsSingleCell ? new RangeRef(Grid.Active.Row, Grid.Active.Col, Grid.Active.Row + clip.Rows - 1, Grid.Active.Col + clip.Cols - 1) : Grid.Selection;
            RangeRef pasted = target;
            if (clip.Cut && _clipSheet is { IsProtected: true } from && clip.Source.Cells().Any(c => !from.CanEdit(c)))
            {
                DialogBuilder.Info(Owner, "La hoja de donde cortó está protegida: use Copiar.", "NovaCalc");
                return;
            }
            var area = new RangeRef(target.Row1, target.Col1, Math.Max(target.Row2, target.Row1 + clip.Rows - 1), Math.Max(target.Col2, target.Col1 + clip.Cols - 1));
            var allowed = ActiveSheet.IsProtected && area.Count <= 1_000_000 && area.Cells().All(ActiveSheet.CanEdit);
            if (!Change("Pegar", null, () => pasted = SheetOps.Paste(Workbook, ActiveSheet, clip, target, pasteMode, _clipSheet), wholeBook: allowed)) return;
            if (clip.Cut) { _clip = null; Grid.CopySource = null; }
            Grid.Select(pasted, pasted.TopLeft);
            return;
        }
        if (string.IsNullOrEmpty(systemText)) return;

        // Texto de otra aplicación (Excel, navegador, Bloc de notas): filas por línea, columnas por tabulador.
        var lines = systemText.Replace("\r\n", "\n").TrimEnd('\n').Split('\n');
        var start = Grid.Active;
        var cells = new List<(CellRef, string)>();
        for (var r = 0; r < lines.Length; r++)
        {
            var fields = lines[r].Split('\t');
            for (var c = 0; c < fields.Length; c++) cells.Add((start.Offset(r, c), fields[c]));
        }
        Change("Pegar", cells.Select(x => x.Item1), () =>
        {
            foreach (var (at, text) in cells) if (at.IsValid) Workbook.Engine.SetInput(ActiveSheet, at, text);
        });
        var cols = lines.Max(l => l.Split('\t').Length);
        var range = new RangeRef(start.Row, start.Col, start.Row + lines.Length - 1, start.Col + cols - 1);
        Grid.Select(range, start);
    }

    [RelayCommand]
    private void FormatPainter()
    {
        _formatPainter = ActiveSheet.Get(Grid.Active)?.Style ?? CellStyle.Default;
        IsFormatPainterActive = true;
    }

    // ─────────────────────────────── Formato ───────────────────────────────

    [RelayCommand] private void Bold() => ApplyStyle("Negrita", s => s with { Bold = !IsBold });
    [RelayCommand] private void Italic() => ApplyStyle("Cursiva", s => s with { Italic = !IsItalic });
    [RelayCommand] private void Underline() => ApplyStyle("Subrayado", s => s with { Underline = !IsUnderline });
    [RelayCommand] private void Strike() => ApplyStyle("Tachado", s => s with { Strike = !s.Strike });
    [RelayCommand] private void Wrap() => ApplyStyle("Ajustar texto", s => s with { Wrap = !IsWrap });
    [RelayCommand] private void Align(string align) => ApplyStyle("Alinear", s => s with { HAlign = Enum.Parse<HAlign>(align) });
    [RelayCommand] private void VAlignTo(string align) => ApplyStyle("Alinear", s => s with { VAlign = Enum.Parse<VAlign>(align) });
    [RelayCommand] private void FontColor(ColorChoice c) => ApplyStyle("Color de fuente", s => s with { FontColor = c.Hex ?? "#000000" });
    [RelayCommand] private void FillColor(ColorChoice c) => ApplyStyle("Relleno", s => s with { Fill = c.Hex });
    [RelayCommand] private void GrowFont(string delta) => ApplyStyle("Tamaño de fuente", s => s with { FontSize = Math.Clamp(s.FontSize + double.Parse(delta, CultureInfo.InvariantCulture), 6, 72) });
    [RelayCommand] private void NumberFormat(string code) => ApplyStyle("Formato de número", s => s with { NumberFormat = code });

    [RelayCommand]
    private void BorderSet(string kind)
    {
        var sel = ClampToUsed(Grid.Selection);
        var cells = SelectedCells().ToList();
        Change("Bordes", cells, () =>
        {
            foreach (var c in cells)
            {
                var cell = ActiveSheet.GetOrCreate(c);
                var b = kind switch
                {
                    "none" => Borders.None,
                    "all" => Borders.All,
                    "bottom" => cell.Style.Borders | (c.Row == sel.Row2 ? Borders.Bottom : Borders.None),
                    "outside" => cell.Style.Borders
                                 | (c.Row == sel.Row1 ? Borders.Top : 0) | (c.Row == sel.Row2 ? Borders.Bottom : 0)
                                 | (c.Col == sel.Col1 ? Borders.Left : 0) | (c.Col == sel.Col2 ? Borders.Right : 0),
                    "thickbottom" => cell.Style.Borders | (c.Row == sel.Row2 ? Borders.Bottom : Borders.None),
                    _ => cell.Style.Borders,
                };
                cell.Style = cell.Style with { Borders = b };
                ActiveSheet.Set(c, cell);
            }
        });
    }

    [RelayCommand]
    private void Decimals(string direction)
    {
        var current = ActiveSheet.Get(Grid.Active)?.Style.NumberFormat ?? "General";
        var code = current == "General" ? (direction == "more" ? "0.0" : "0") : AdjustDecimals(current, direction == "more");
        NumberFormat(code);
    }

    private static string AdjustDecimals(string format, bool more)
    {
        var dot = format.IndexOf('.');
        if (more)
        {
            if (dot < 0)
            {
                var lastZero = format.LastIndexOf('0');
                return lastZero < 0 ? format : format.Insert(lastZero + 1, ".0");
            }
            return format.Insert(dot + 1, "0");
        }
        if (dot < 0) return format;
        var end = dot + 1;
        if (end < format.Length && format[end] is '0' or '#')
        {
            var next = format.Remove(end, 1);
            return next.Length > dot + 1 && next[dot + 1] is '0' or '#' ? next : next.Remove(dot, 1);
        }
        return format;
    }

    [RelayCommand]
    private void Merge()
    {
        var sel = Grid.Selection;
        if (sel.IsSingleCell || sel.Count > 100000) return;
        var existing = ActiveSheet.Merges.Where(m => m.Intersects(sel)).ToList();
        if (existing.Count > 0)
        {
            Change("Separar celdas", null, () => { foreach (var m in existing) ActiveSheet.Merges.Remove(m); });
            return;
        }
        var nonEmpty = sel.Cells().Count(c => ActiveSheet.Get(c)?.Value is not null);
        if (nonEmpty > 1 && !DialogBuilder.Confirm(Owner, "Al combinar sólo se conserva el valor de la celda superior izquierda. ¿Continuar?")) return;
        Change("Combinar y centrar", null, () =>
        {
            foreach (var c in sel.Cells().Skip(1)) if (ActiveSheet.Get(c) is { } cell) { cell.Value = null; cell.Formula = null; ActiveSheet.Set(c, cell); }
            ActiveSheet.Merges.Add(sel);
            var first = ActiveSheet.GetOrCreate(sel.TopLeft);
            first.Style = first.Style with { HAlign = HAlign.Center, VAlign = VAlign.Center };
            Workbook.Engine.RecalculateAll();
        });
        Grid.Select(sel, sel.TopLeft);
    }

    [RelayCommand]
    private void FormatCells()
    {
        var style = ActiveSheet.Get(Grid.Active)?.Style ?? CellStyle.Default;
        if (CalcDialogs.FormatCells(Owner, style) is { } result) ApplyStyle("Formato de celdas", s => result(s));
    }

    [RelayCommand]
    private void ColumnWidth()
    {
        var current = ActiveSheet.ColumnWidth(Grid.Active.Col);
        if (DialogBuilder.Prompt(Owner, "Ancho de columna", "Ancho (píxeles):", DialogBuilder.Fmt(current)) is not { } text ||
            !double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var w) || w < 0 || w > 2000) return;
        var sel = Grid.Selection;
        Change("Ancho de columna", null, () => { for (var c = sel.Col1; c <= Math.Min(sel.Col2, sel.Col1 + 500); c++) ActiveSheet.ColumnWidths[c] = w; });
    }

    [RelayCommand]
    private void RowHeight()
    {
        var current = ActiveSheet.RowHeight(Grid.Active.Row);
        if (DialogBuilder.Prompt(Owner, "Alto de fila", "Alto (píxeles):", DialogBuilder.Fmt(current)) is not { } text ||
            !double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var h) || h < 0 || h > 600) return;
        var sel = Grid.Selection;
        Change("Alto de fila", null, () => { for (var r = sel.Row1; r <= Math.Min(sel.Row2, sel.Row1 + 2000); r++) ActiveSheet.RowHeights[r] = h; });
    }

    public void CommitResize(bool rows, int index, double size, double original)
    {
        // La cuadrícula aplicó el tamaño durante el arrastre: se restaura el original y se registra el cambio.
        var dictionary = rows ? ActiveSheet.RowHeights : ActiveSheet.ColumnWidths;
        dictionary[index] = original;
        Change(rows ? "Alto de fila" : "Ancho de columna", null, () => dictionary[index] = size);
    }

    public void AutoFit(bool rows, int index)
    {
        if (rows) Change("Autoajustar fila", null, () => ActiveSheet.RowHeights.Remove(index));
        else
        {
            var width = Grid.MeasureColumn(index);
            Change("Autoajustar columna", null, () => ActiveSheet.ColumnWidths[index] = width);
        }
    }

    // ─────────────────────────────── Celdas, filas y columnas ───────────────────────────────

    [RelayCommand]
    private void InsertRows()
    {
        var sel = Grid.Selection;
        Change("Insertar filas", null, () => SheetOps.ShiftStructure(Workbook, ActiveSheet, true, sel.Row1, Math.Min(sel.Rows, 10000)));
    }

    [RelayCommand]
    private void DeleteRows()
    {
        var sel = Grid.Selection;
        Change("Eliminar filas", null, () => SheetOps.ShiftStructure(Workbook, ActiveSheet, true, sel.Row1, -Math.Min(sel.Rows, CellRef.MaxRows - sel.Row1)));
    }

    [RelayCommand]
    private void InsertColumns()
    {
        var sel = Grid.Selection;
        Change("Insertar columnas", null, () => SheetOps.ShiftStructure(Workbook, ActiveSheet, false, sel.Col1, Math.Min(sel.Cols, 1000)));
    }

    [RelayCommand]
    private void DeleteColumns()
    {
        var sel = Grid.Selection;
        Change("Eliminar columnas", null, () => SheetOps.ShiftStructure(Workbook, ActiveSheet, false, sel.Col1, -Math.Min(sel.Cols, CellRef.MaxCols - sel.Col1)));
    }

    [RelayCommand]
    private void Fill(string direction)
    {
        var sel = ClampToUsed(Grid.Selection);
        if (sel.IsSingleCell) return;
        Change(direction == "down" ? "Rellenar hacia abajo" : "Rellenar hacia la derecha", sel.Cells(), () =>
            SheetOps.FillFromEdge(Workbook, ActiveSheet, sel, direction == "down"));
    }

    public void FillSeries(RangeRef source, RangeRef target)
    {
        Change("Rellenar serie", target.Cells(), () => SheetOps.FillSeries(Workbook, ActiveSheet, source, target));
        Grid.Select(target, Grid.Active);
    }

    // ─────────────────────────────── Fórmulas ───────────────────────────────

    /// <summary>Autosuma: escribe =SUMA(…) (u otra función) bajo la columna o a la derecha de la fila seleccionada.</summary>
    [RelayCommand]
    private void AutoSum(string function)
    {
        var sel = Grid.Selection;
        CellRef target;
        RangeRef source;
        if (!sel.IsSingleCell)
        {
            source = ClampToUsed(sel);
            target = source.Rows >= source.Cols ? new CellRef(source.Row2 + 1, source.Col1) : new CellRef(source.Row1, source.Col2 + 1);
            if (source.Rows >= source.Cols && source.Cols > 1)
            {
                // Varias columnas: un total bajo cada una.
                var cells = Enumerable.Range(source.Col1, source.Cols).Select(c => new CellRef(source.Row2 + 1, c)).ToList();
                Change("Autosuma", cells, () =>
                {
                    foreach (var c in cells)
                        Workbook.Engine.SetInput(ActiveSheet, c, $"={function}({new RangeRef(source.Row1, c.Col, source.Row2, c.Col)})");
                });
                return;
            }
        }
        else
        {
            target = Grid.Active;
            var r = target.Row - 1;
            while (r >= 0 && ActiveSheet.ValueAt(new CellRef(r, target.Col)) is double) r--;
            if (r < target.Row - 1) source = new RangeRef(r + 1, target.Col, target.Row - 1, target.Col);
            else
            {
                var c = target.Col - 1;
                while (c >= 0 && ActiveSheet.ValueAt(new CellRef(target.Row, c)) is double) c--;
                if (c == target.Col - 1) { BeginEditWith?.Invoke(this, $"={function}()"); return; }
                source = new RangeRef(target.Row, c + 1, target.Row, target.Col - 1);
            }
        }
        Change("Autosuma", new[] { target }, () => Workbook.Engine.SetInput(ActiveSheet, target, $"={function}({source})"));
        Grid.Select(RangeRef.Single(target), target);
    }

    /// <summary>La vista abre la edición con este texto (para funciones sin rango evidente).</summary>
    public event EventHandler<string>? BeginEditWith;

    [RelayCommand]
    private void InsertFunction()
    {
        if (CalcDialogs.InsertFunction(Owner) is { } def) BeginEditWith?.Invoke(this, "=" + def.Spanish + "(");
    }

    [RelayCommand]
    private void Recalculate()
    {
        Workbook.Engine.RecalculateAll();
        Refresh();
    }

    // ─────────────────────────────── Datos ───────────────────────────────

    private RangeRef DataRegion()
    {
        var sel = Grid.Selection;
        return sel.IsSingleCell ? SheetOps.CurrentRegion(ActiveSheet, Grid.Active) : ClampToUsed(sel);
    }

    private static bool LooksLikeHeader(Worksheet sheet, RangeRef r) =>
        r.Rows > 1 && Enumerable.Range(r.Col1, r.Cols).All(c => sheet.ValueAt(new CellRef(r.Row1, c)) is string or null)
                   && Enumerable.Range(r.Col1, r.Cols).Any(c => sheet.ValueAt(new CellRef(r.Row1 + 1, c)) is double);

    [RelayCommand]
    private void Sort(string direction)
    {
        var region = DataRegion();
        var header = LooksLikeHeader(ActiveSheet, region);
        Change("Ordenar", null, () => SheetOps.Sort(Workbook, ActiveSheet, region,
            new[] { new SheetOps.SortKey(Grid.Active.Col, direction == "desc") }, header));
    }

    [RelayCommand]
    private void CustomSort()
    {
        var region = DataRegion();
        if (CalcDialogs.Sort(Owner, ActiveSheet, region, LooksLikeHeader(ActiveSheet, region)) is not var (keys, header)) return;
        Change("Ordenar", null, () => SheetOps.Sort(Workbook, ActiveSheet, region, keys, header));
    }

    [RelayCommand]
    private void ToggleFilter()
    {
        if (ActiveSheet.Filter is not null)
        {
            Change("Quitar filtro", null, () =>
            {
                ActiveSheet.Filter.HiddenValues.Clear();
                SheetOps.ApplyFilter(ActiveSheet);
                ActiveSheet.Filter = null;
                Workbook.Engine.RecalculateAll();
            });
            return;
        }
        var region = DataRegion();
        if (region.Rows < 2) { DialogBuilder.Info(Owner, "Seleccione una tabla con encabezados para filtrar."); return; }
        Change("Filtro", null, () => ActiveSheet.Filter = new AutoFilter(region));
    }

    public void ApplyColumnFilter(int col, HashSet<string> hidden)
    {
        if (ActiveSheet.Filter is null) return;
        Change("Filtrar", null, () =>
        {
            if (hidden.Count == 0) ActiveSheet.Filter.HiddenValues.Remove(col);
            else ActiveSheet.Filter.HiddenValues[col] = hidden;
            SheetOps.ApplyFilter(ActiveSheet, Workbook);
        });
    }

    public void SortColumn(int col, bool descending)
    {
        if (ActiveSheet.Filter is not { } f) return;
        Change("Ordenar", null, () => SheetOps.Sort(Workbook, ActiveSheet, f.Range, new[] { new SheetOps.SortKey(col, descending) }, hasHeader: true));
    }

    [RelayCommand]
    private void ConditionalFormat()
    {
        var range = ClampToUsed(Grid.Selection);
        if (CalcDialogs.ConditionalFormat(Owner, range) is { } rule)
            Change("Formato condicional", null, () => ActiveSheet.ConditionalFormats.Add(rule));
    }

    [RelayCommand]
    private void ClearConditionalFormats()
    {
        var sel = Grid.Selection;
        Change("Borrar reglas", null, () => ActiveSheet.ConditionalFormats.RemoveAll(c => c.Range.Intersects(sel)));
    }

    [RelayCommand]
    private void DataValidation()
    {
        var range = ClampToUsed(Grid.Selection);
        if (CalcDialogs.DataValidation(Owner, range, SheetOps.ValidationAt(ActiveSheet, Grid.Active)) is not { } result) return;
        Change("Validación de datos", null, () =>
        {
            ActiveSheet.Validations.RemoveAll(v => v.Range == range);
            if (result.Kind != (ValidationKind)(-1)) ActiveSheet.Validations.Add(result);
        });
    }

    public void SetListValue(string value) =>
        Change("Elegir de la lista", new[] { Grid.Active }, () => Workbook.Engine.SetInput(ActiveSheet, Grid.Active, value));

    [RelayCommand]
    private void ImportCsv()
    {
        var dialog = new OpenFileDialog { Filter = "Archivos CSV|*.csv;*.txt|Todos los archivos|*.*", Title = "Importar CSV" };
        if (dialog.ShowDialog(Owner) != true) return;
        Workbook imported;
        try { imported = Csv.Import(File.ReadAllBytes(dialog.FileName)); }
        catch (IOException ex) { DialogBuilder.Error(Owner, ex.Message); return; }
        Worksheet? sheet = null;
        Change("Importar CSV", null, () =>
        {
            sheet = imported.Sheets[0];
            sheet.Name = Workbook.FindSheet(Path.GetFileNameWithoutExtension(dialog.FileName)) is null && Workbook.ValidateSheetName(Path.GetFileNameWithoutExtension(dialog.FileName), null) is null
                ? Path.GetFileNameWithoutExtension(dialog.FileName) : Workbook.NextSheetName();
            Workbook.Sheets.Add(sheet);
            Workbook.Engine.RecalculateAll();
        }, wholeBook: true);
        SyncSheets();
        ActivateSheet(sheet!);
    }

    [RelayCommand]
    private void ExportCsv()
    {
        var dialog = new SaveFileDialog { Filter = "CSV (delimitado por comas)|*.csv", FileName = ActiveSheet.Name, Title = "Exportar hoja a CSV" };
        if (dialog.ShowDialog(Owner) != true) return;
        try
        {
            Core.Storage.AtomicFileWriter.WriteAllBytesAsync(dialog.FileName, Csv.Export(ActiveSheet)).GetAwaiter().GetResult();
            DialogBuilder.Info(Owner, $"Hoja «{ActiveSheet.Name}» exportada a:\n{dialog.FileName}");
        }
        catch (IOException ex) { DialogBuilder.Error(Owner, ex.Message); }
    }

    [RelayCommand]
    private void Pivot()
    {
        var region = DataRegion();
        if (!LooksLikeHeader(ActiveSheet, region) && region.Rows < 2) { DialogBuilder.Info(Owner, "Seleccione una tabla con encabezados (por ejemplo Mes, Zona, Ventas)."); return; }
        if (CalcDialogs.Pivot(Owner, ActiveSheet, region, Workbook) is not { } def) return;
        Worksheet? target = null;
        Change("Tabla dinámica", null, () => target = SheetOps.BuildPivot(Workbook, def), wholeBook: true);
        SyncSheets();
        ActivateSheet(target!);
    }

    [RelayCommand]
    private void RefreshPivots()
    {
        if (Workbook.Pivots.Count == 0) { DialogBuilder.Info(Owner, "El libro no tiene tablas dinámicas."); return; }
        var missing = Workbook.Pivots.Where(p => Workbook.FindSheet(p.SourceSheet) is null).Select(p => p.TargetSheet).ToList();
        Change("Actualizar tablas dinámicas", null, () =>
        {
            foreach (var p in Workbook.Pivots.Where(p => !missing.Contains(p.TargetSheet)).ToList()) SheetOps.BuildPivot(Workbook, p);
        }, wholeBook: true);
        if (missing.Count > 0) DialogBuilder.Info(Owner, "No se actualizó, porque su hoja de origen ya no existe: " + string.Join(", ", missing) + ".", "NovaCalc");
    }

    // ─────────────────────────────── Nombres, objetivo y protección ───────────────────────────────

    [RelayCommand]
    private void Names()
    {
        if (CalcDialogs.Names(Owner, Workbook, ActiveSheet, ClampToUsed(Grid.Selection)) is not { } names) return;
        Change("Nombres definidos", null, () =>
        {
            Workbook.Names.Clear();
            Workbook.Names.AddRange(names);
            Workbook.Engine.RecalculateAll();
        }, wholeBook: true);
    }

    /// <summary>Va a las celdas de un nombre definido. Devuelve false si no existe o no es un rango.</summary>
    public bool GoToName(string name)
    {
        var (sheetName, range) = Workbook.FindName(name, ActiveSheet)?.Formula switch
        {
            RangeNode g => (g.Sheet, (RangeRef?)g.Range),
            RefNode r => (r.Sheet, RangeRef.Single(r.Cell)),
            _ => (null, null),
        };
        if (range is not { } target || Workbook.Engine.ResolveSheet(ActiveSheet, sheetName) is not { } sheet) return false;
        if (sheet != ActiveSheet) ActivateSheet(sheet);
        Grid.Select(target, target.TopLeft);
        return true;
    }

    [RelayCommand]
    private void GoalSeek()
    {
        if (CalcDialogs.GoalSeek(Owner, Grid.Active) is not var (target, goal, changing)) return;
        if (ActiveSheet.Get(target)?.HasFormula != true) { DialogBuilder.Info(Owner, $"La celda {target} debe tener una fórmula.", "Buscar objetivo"); return; }
        if (ActiveSheet.Get(changing)?.HasFormula == true) { DialogBuilder.Info(Owner, $"La celda {changing} debe tener un valor, no una fórmula.", "Buscar objetivo"); return; }
        double? found = null;
        if (!Change("Buscar objetivo", new[] { changing }, () => found = SheetOps.GoalSeek(Workbook, ActiveSheet, target, goal, changing))) return;
        if (found is null) _document.Undo.Undo();
        DialogBuilder.Info(Owner, found is { } x
            ? $"Encontrado: con {changing} = {V.FormatGeneral(x)}, {target} da {SheetOps.DisplayText(ActiveSheet, target)}."
            : $"No se encontró un valor de {changing} con el que {target} dé {V.FormatGeneral(goal)}.", "Buscar objetivo");
    }

    public bool IsSheetProtected => ActiveSheet.IsProtected;
    public string ProtectLabel => ActiveSheet.IsProtected ? "Desproteger\nhoja" : "Proteger\nhoja";

    [RelayCommand]
    private void ProtectSheet()
    {
        if (ActiveSheet.Protection is { } protection)
        {
            if (SheetPassword.HasPassword(protection))
            {
                var typed = CalcDialogs.Password(Owner, "Desproteger hoja", "Escriba la contraseña con la que se protegió la hoja.", confirm: false);
                if (typed is null) return;
                if (!SheetPassword.Verify(protection, typed)) { DialogBuilder.Error(Owner, "La contraseña no es correcta.", "NovaCalc"); return; }
            }
            Change("Desproteger hoja", null, () => ActiveSheet.Protection = null, wholeBook: true);
            return;
        }
        var password = CalcDialogs.Password(Owner, "Proteger hoja",
            "Evita cambios por descuido en las celdas bloqueadas; no cifra el contenido. Déjela vacía para proteger sin contraseña. " +
            "Para permitir cambios en algunas celdas, desmarque antes «Bloqueada» en Formato de celdas (Ctrl+1).", confirm: true);
        if (password is null) return;
        Change("Proteger hoja", null, () => ActiveSheet.Protection = SheetPassword.Create(password), wholeBook: true);
    }

    [RelayCommand]
    private void PrintArea(string what)
    {
        var area = ClampToUsed(Grid.Selection);
        Change("Área de impresión", null, () => ActiveSheet.PrintArea = what == "set" ? area : null);
        if (what == "set") DialogBuilder.Info(Owner, $"Sólo se imprimirá {area}.", "NovaCalc");
    }

    [RelayCommand]
    private void Sparkline(string? what)
    {
        var selection = ClampToUsed(Grid.Selection);
        if (what == "clear")
        {
            Change("Borrar minigráficos", null, () => ActiveSheet.Sparklines.RemoveAll(k => selection.Contains(k.Cell)));
            return;
        }
        if (CalcDialogs.Sparkline(Owner, selection) is not var (data, at, kind, color)) return;
        Change("Insertar minigráfico", null, () =>
        {
            for (var i = 0; i < data.Rows; i++)
            {
                var cell = at.Offset(i, 0);
                ActiveSheet.Sparklines.RemoveAll(k => k.Cell == cell);
                ActiveSheet.Sparklines.Add(new Sparkline(cell, new RangeRef(data.Row1 + i, data.Col1, data.Row1 + i, data.Col2), kind, color));
            }
        });
    }

    [RelayCommand]
    private void InsertPicture()
    {
        var dialog = new OpenFileDialog { Filter = "Imágenes|*.png;*.jpg;*.jpeg;*.gif;*.bmp", Title = "Insertar imagen" };
        if (dialog.ShowDialog(Owner) != true) return;
        try
        {
            var bytes = File.ReadAllBytes(dialog.FileName);
            var image = SheetGrid.LoadImage(bytes) ?? throw new NotSupportedException();
            var scale = Math.Min(1, 480 / Math.Max(image.Width, image.Height));
            var type = Path.GetExtension(dialog.FileName).ToLowerInvariant() switch { ".png" => "image/png", ".gif" => "image/gif", ".bmp" => "image/bmp", _ => "image/jpeg" };
            double left = 0, top = 0;
            for (var c = 0; c < Grid.Active.Col; c++) left += ActiveSheet.ColumnWidth(c);
            for (var r = 0; r < Grid.Active.Row; r++) top += ActiveSheet.RowHeight(r);
            Change("Insertar imagen", null, () => ActiveSheet.Pictures.Add(new SheetPicture(bytes, type, left, top, image.Width * scale, image.Height * scale, Path.GetFileNameWithoutExtension(dialog.FileName))));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or NotSupportedException)
        {
            DialogBuilder.Error(Owner, "No se pudo abrir la imagen. " + (ex is NotSupportedException ? "El formato no se reconoce." : ex.Message), "NovaCalc");
        }
    }

    public void ReplacePicture(SheetPicture picture, SheetPicture? replacement) => Change(replacement is null ? "Eliminar imagen" : "Mover imagen", null, () =>
    {
        var index = ActiveSheet.Pictures.IndexOf(picture);
        if (index < 0) return;
        if (replacement is null) ActiveSheet.Pictures.RemoveAt(index);
        else ActiveSheet.Pictures[index] = replacement;
    });

    // ─────────────────────────────── Buscar ───────────────────────────────

    public bool FindNext(string text, bool matchCase)
    {
        var hits = SheetOps.Find(ActiveSheet, text, matchCase, inFormulas: false).ToList();
        if (hits.Count == 0) return false;
        var index = hits.FindIndex(c => c.Row > Grid.Active.Row || (c.Row == Grid.Active.Row && c.Col > Grid.Active.Col));
        var target = hits[index < 0 ? 0 : index];
        Grid.Select(RangeRef.Single(target), target);
        return true;
    }

    public int ReplaceAll(string find, string replacement, bool matchCase)
    {
        var count = 0;
        Change("Reemplazar todo", null, () => count = SheetOps.ReplaceAll(Workbook, ActiveSheet, find, replacement, matchCase));
        return count;
    }

    [RelayCommand]
    private void Find(string mode) => FindRequested?.Invoke(this, mode == "replace");

    public event EventHandler<bool>? FindRequested;

    [RelayCommand]
    private void SpellCheck() => new SpellCheckWindow(this, _document.Services.Proofing) { Owner = Owner }.ShowDialog();

    // ─────────────────────────────── Insertar gráficos ───────────────────────────────

    [RelayCommand]
    private void InsertChart(string kind)
    {
        var region = DataRegion();
        if (region.IsSingleCell || ChartData.Extract(ActiveSheet, region).Series.All(s => s.Values.All(v => v is null)))
        {
            DialogBuilder.Info(Owner, "Seleccione los datos del gráfico (por ejemplo una columna de nombres y otra de importes, con encabezados).");
            return;
        }
        // A la derecha de los datos (de la tabla completa, no sólo de la selección).
        var lastCol = Math.Max(region.Col2, SheetOps.CurrentRegion(ActiveSheet, region.TopLeft).Col2);
        var left = 0.0;
        for (var c = 0; c <= lastCol; c++) left += ActiveSheet.ColumnWidth(c);
        var top = 0.0;
        for (var r = 0; r < region.Row1; r++) top += ActiveSheet.RowHeight(r);
        var chart = new ChartModel
        {
            Kind = Enum.Parse<ChartKind>(kind),
            Data = region,
            Title = ActiveSheet.ValueAt(region.TopLeft) is string t && region.Cols == 2 ? SheetOps.DisplayText(ActiveSheet, new CellRef(region.Row1, region.Col2)) : "",
            Left = left + 16,
            Top = top,
        };
        Change("Insertar gráfico", null, () => ActiveSheet.Charts.Add(chart));
    }

    public void UpdateChart(ChartModel chart, Action<ChartModel> change) =>
        Change("Modificar gráfico", null, () => change(chart));

    public void DeleteChart(ChartModel chart) =>
        Change("Eliminar gráfico", null, () => ActiveSheet.Charts.Remove(chart));

    // ─────────────────────────────── Vista ───────────────────────────────

    [RelayCommand]
    private void Freeze(string how)
    {
        var active = Grid.Active;
        Change("Inmovilizar paneles", null, () =>
        {
            switch (how)
            {
                case "row": ActiveSheet.FreezeRows = 1; ActiveSheet.FreezeCols = 0; break;
                case "col": ActiveSheet.FreezeRows = 0; ActiveSheet.FreezeCols = 1; break;
                case "none": ActiveSheet.FreezeRows = 0; ActiveSheet.FreezeCols = 0; break;
                default: ActiveSheet.FreezeRows = active.Row; ActiveSheet.FreezeCols = active.Col; break;
            }
        });
        Grid.ScrollTo(0, 0);
    }

    [RelayCommand]
    private void ZoomBy(string delta)
    {
        Grid.SetZoom(Grid.Zoom + double.Parse(delta, CultureInfo.InvariantCulture));
        RefreshZoom();
    }

    [RelayCommand]
    private void ZoomTo(string value)
    {
        Grid.SetZoom(double.Parse(value, CultureInfo.InvariantCulture));
        RefreshZoom();
    }

    [RelayCommand]
    private void ToggleHeaders()
    {
        Grid.ShowHeaders = !Grid.ShowHeaders;
        Grid.RebuildAxes();
    }

    [RelayCommand]
    private void Print() => CalcPrint.Print(Workbook, ActiveSheet, ClampToUsed(Grid.Selection), Owner, _document.DisplayName);

    [RelayCommand]
    private void PrintPreview() => CalcPrint.Preview(Workbook, ActiveSheet, Owner, _document.DisplayName);

    // ─────────────────────────────── Autocorrección (barra de estado) ───────────────────────────────

    public bool AutoCorrectEnabled
    {
        get => _document.Services.Settings().AutoCorrectEnabled;
        set
        {
            var s = _document.Services.Settings().Clone();
            s.AutoCorrectEnabled = value;
            _document.Services.SaveSettings(s);
            OnPropertyChanged();
        }
    }

    public bool SpellEnabled
    {
        get => _document.Services.Settings().SpellCheckEnabled;
        set
        {
            var s = _document.Services.Settings().Clone();
            s.SpellCheckEnabled = value;
            _document.Services.SaveSettings(s);
            OnPropertyChanged();
            Grid.Refresh();
        }
    }

    /// <summary>Pestaña «IA»: pide al shell que abra el asistente con una tarea.</summary>
    [RelayCommand]
    private void Assistant(string? action) => NovaOffice.Core.Modules.AssistantRequests.Request(_document, action ?? "panel");
}
