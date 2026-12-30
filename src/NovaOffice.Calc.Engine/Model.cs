using NovaOffice.Calc.Engine.Formulas;

namespace NovaOffice.Calc.Engine;

public enum HAlign { General, Left, Center, Right }

public enum VAlign { Bottom, Center, Top }

[Flags]
public enum Borders { None = 0, Left = 1, Top = 2, Right = 4, Bottom = 8, All = 15 }

/// <summary>Formato de una celda (inmutable; se cambia con "with").</summary>
public sealed record CellStyle
{
    public static readonly CellStyle Default = new();

    public string FontFamily { get; init; } = "Calibri";
    public double FontSize { get; init; } = 11;
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Underline { get; init; }
    public bool Strike { get; init; }
    public string FontColor { get; init; } = "#000000";
    public string? Fill { get; init; }
    public HAlign HAlign { get; init; }
    public VAlign VAlign { get; init; }
    public bool Wrap { get; init; }
    public string NumberFormat { get; init; } = "General";
    public Borders Borders { get; init; }
    public string BorderColor { get; init; } = "#000000";
    /// <summary>Con la hoja protegida, la celda no se puede cambiar (como en Excel, viene activado).</summary>
    public bool Locked { get; init; } = true;
}

/// <summary>Celda: lo que escribió el usuario, su fórmula (si la hay), su valor calculado y su formato.</summary>
public sealed class Cell
{
    public object? Value { get; set; }
    public Node? Formula { get; set; }
    public CellStyle Style { get; set; } = CellStyle.Default;

    /// <summary>Fórmula matricial leída de un archivo ({=…}): su resultado puede ocupar varias celdas.</summary>
    public bool Array { get; set; }

    /// <summary>El valor lo puso una fórmula matricial de otra celda (la clave de esa celda).</summary>
    public long? SpillOwner { get; set; }

    public bool HasFormula => Formula is not null;
    public bool IsEmpty => Value is null && Formula is null && ReferenceEquals(Style, CellStyle.Default);

    public Cell Clone() => new() { Value = Value, Formula = Formula, Style = Style, Array = Array, SpillOwner = SpillOwner };
}

public enum ConditionKind { GreaterThan, LessThan, Between, EqualTo, TextContains, Duplicate, ColorScale, GreaterOrEqual, LessOrEqual, NotEqualTo, NotBetween }

/// <summary>Regla de formato condicional.</summary>
public sealed record ConditionalFormat(RangeRef Range, ConditionKind Kind, double Value1 = 0, double Value2 = 0,
    string Text = "", string? Fill = "#FFC7CE", string? FontColor = "#9C0006",
    string LowColor = "#F8696B", string HighColor = "#63BE7B");

public enum ValidationKind { List, WholeNumber, Decimal, Date, TextLength }

public enum ValidationOperator { Between, NotBetween, Equal, NotEqual, GreaterThan, LessThan, GreaterOrEqual, LessOrEqual }

/// <summary>
/// Validación de datos (lista desplegable o límites). Con operadores de un solo valor (igual, mayor que…) el valor es
/// <see cref="Min"/>. Si un límite es una fórmula, <see cref="MinFormula"/> o <see cref="MaxFormula"/> tiene su texto.
/// </summary>
public sealed record DataValidation(RangeRef Range, ValidationKind Kind, string ListSource = "",
    double Min = double.MinValue, double Max = double.MaxValue, string ErrorMessage = "El valor no es válido para esta celda.",
    ValidationOperator Operator = ValidationOperator.Between, string? MinFormula = null, string? MaxFormula = null);

/// <summary>Nombre definido: del libro (Sheet = null) o sólo visible en una hoja.</summary>
public sealed record NamedRange(string Name, Node Formula, string? Sheet = null);

public enum SparklineKind { Line, Column, WinLoss }

/// <summary>Minigráfico dentro de una celda.</summary>
public sealed record Sparkline(CellRef Cell, RangeRef Data, SparklineKind Kind = SparklineKind.Line, string Color = "#217346", string? DataSheet = null);

/// <summary>Imagen flotante sobre la hoja (posición en píxeles a zoom 100 %).</summary>
public sealed record SheetPicture(byte[] Bytes, string ContentType, double Left, double Top, double Width, double Height, string Name = "Imagen");

/// <summary>Autofiltro: rango con encabezados y valores ocultos por columna.</summary>
public sealed class AutoFilter
{
    public AutoFilter(RangeRef range) => Range = range;
    public RangeRef Range { get; set; }
    public Dictionary<int, HashSet<string>> HiddenValues { get; } = new();
}

public enum ChartKind { Column, Bar, Line, Pie, Area, Scatter }

/// <summary>Gráfico flotante sobre la hoja, vinculado a un rango de datos.</summary>
public sealed class ChartModel
{
    public ChartKind Kind { get; set; } = ChartKind.Column;
    public RangeRef Data { get; set; }
    public string Title { get; set; } = "";
    public bool ShowLegend { get; set; } = true;
    /// <summary>Posición en píxeles (a zoom 100 %) desde la esquina de la hoja.</summary>
    public double Left { get; set; } = 400;
    public double Top { get; set; } = 40;
    public double Width { get; set; } = 480;
    public double Height { get; set; } = 288;
}

public enum Aggregate { Sum, Count, Average, Max, Min }

/// <summary>Definición de una tabla dinámica básica (para poder actualizarla).</summary>
public sealed record PivotDefinition(string SourceSheet, RangeRef Source, int RowField, int? ColumnField, int ValueField,
    Aggregate Aggregate, string TargetSheet);

/// <summary>Hoja de cálculo con almacenamiento disperso (sólo celdas usadas).</summary>
public sealed class Worksheet
{
    public const double DefaultColumnWidth = 80;
    public const double DefaultRowHeight = 22;

    private readonly Dictionary<long, Cell> _cells = new();

    public Worksheet(string name) => Name = name;

    public string Name { get; set; }
    public Dictionary<int, double> ColumnWidths { get; } = new();
    public Dictionary<int, double> RowHeights { get; } = new();
    public List<RangeRef> Merges { get; } = new();
    public int FreezeRows { get; set; }
    public int FreezeCols { get; set; }
    public bool ShowGridLines { get; set; } = true;
    public List<ConditionalFormat> ConditionalFormats { get; } = new();
    public List<DataValidation> Validations { get; } = new();
    public AutoFilter? Filter { get; set; }
    public HashSet<int> HiddenRows { get; } = new();
    public List<ChartModel> Charts { get; } = new();
    public List<Sparkline> Sparklines { get; } = new();
    public List<SheetPicture> Pictures { get; } = new();

    /// <summary>Área que se imprime (null = toda el área usada).</summary>
    public RangeRef? PrintArea { get; set; }

    /// <summary>Hoja protegida: atributos de la protección tal como se guardan en .xlsx (null = sin proteger).</summary>
    public IReadOnlyDictionary<string, string>? Protection { get; set; }
    public bool IsProtected => Protection is not null;

    /// <summary>Con la hoja protegida, sólo se pueden cambiar las celdas desbloqueadas.</summary>
    public bool CanEdit(CellRef c) => !IsProtected || Get(c) is { Style.Locked: false };

    public IEnumerable<KeyValuePair<CellRef, Cell>> Cells =>
        _cells.Select(kv => new KeyValuePair<CellRef, Cell>(CellRef.FromKey(kv.Key), kv.Value));

    public int CellCount => _cells.Count;

    public Cell? Get(CellRef c) => _cells.GetValueOrDefault(c.Key);

    public Cell GetOrCreate(CellRef c)
    {
        if (!_cells.TryGetValue(c.Key, out var cell)) _cells[c.Key] = cell = new Cell();
        return cell;
    }

    public void Set(CellRef c, Cell? cell)
    {
        if (cell is null || cell.IsEmpty) _cells.Remove(c.Key);
        else
        {
            _cells[c.Key] = cell;
            GrowRow(c.Row, cell.Style.FontSize);
        }
    }

    // Filas cuyo alto se ajustó solo a la letra (las que cambia el usuario o trae el archivo se respetan).
    private readonly HashSet<int> _autoRows = new();

    /// <summary>Como en Excel, una letra grande hace crecer su fila para que el texto no salga cortado.</summary>
    private void GrowRow(int row, double fontSize)
    {
        var needed = Math.Ceiling(fontSize * 96 / 72 * 1.3);
        if (needed <= DefaultRowHeight) return;
        if (RowHeights.TryGetValue(row, out var current) && (!_autoRows.Contains(row) || current >= needed)) return;
        RowHeights[row] = needed;
        _autoRows.Add(row);
    }

    public void Remove(CellRef c) => _cells.Remove(c.Key);

    public object? ValueAt(CellRef c) => Get(c)?.Value;

    /// <summary>Rango usado (null si la hoja está vacía).</summary>
    public RangeRef? UsedRange
    {
        get
        {
            if (_cells.Count == 0) return null;
            int r1 = int.MaxValue, c1 = int.MaxValue, r2 = 0, c2 = 0;
            foreach (var key in _cells.Keys)
            {
                var c = CellRef.FromKey(key);
                r1 = Math.Min(r1, c.Row); c1 = Math.Min(c1, c.Col);
                r2 = Math.Max(r2, c.Row); c2 = Math.Max(c2, c.Col);
            }
            return new RangeRef(r1, c1, r2, c2);
        }
    }

    public double ColumnWidth(int col) => ColumnWidths.TryGetValue(col, out var w) ? w : DefaultColumnWidth;
    public double RowHeight(int row) => HiddenRows.Contains(row) ? 0 : RowHeights.TryGetValue(row, out var h) ? h : DefaultRowHeight;

    public RangeRef? MergeAt(CellRef c) => Merges.Cast<RangeRef?>().FirstOrDefault(m => m!.Value.Contains(c));

    /// <summary>Copia profunda (para deshacer operaciones estructurales).</summary>
    public Worksheet Clone()
    {
        var copy = new Worksheet(Name)
        {
            FreezeRows = FreezeRows, FreezeCols = FreezeCols, ShowGridLines = ShowGridLines, PrintArea = PrintArea, Protection = Protection,
        };
        copy.Sparklines.AddRange(Sparklines);
        copy.Pictures.AddRange(Pictures);
        foreach (var (k, v) in _cells) copy._cells[k] = v.Clone();
        foreach (var (k, v) in ColumnWidths) copy.ColumnWidths[k] = v;
        foreach (var (k, v) in RowHeights) copy.RowHeights[k] = v;
        copy.Merges.AddRange(Merges);
        copy.ConditionalFormats.AddRange(ConditionalFormats);
        copy.Validations.AddRange(Validations);
        foreach (var r in HiddenRows) copy.HiddenRows.Add(r);
        if (Filter is not null)
        {
            copy.Filter = new AutoFilter(Filter.Range);
            foreach (var (k, v) in Filter.HiddenValues) copy.Filter.HiddenValues[k] = new HashSet<string>(v);
        }
        foreach (var ch in Charts)
            copy.Charts.Add(new ChartModel { Kind = ch.Kind, Data = ch.Data, Title = ch.Title, ShowLegend = ch.ShowLegend, Left = ch.Left, Top = ch.Top, Width = ch.Width, Height = ch.Height });
        return copy;
    }

    /// <summary>Restaura el contenido desde una copia (manteniendo la misma instancia).</summary>
    public void RestoreFrom(Worksheet other)
    {
        var src = other.Clone();
        Name = src.Name;
        _cells.Clear();
        foreach (var (k, v) in src._cells) _cells[k] = v;
        ColumnWidths.Clear(); foreach (var (k, v) in src.ColumnWidths) ColumnWidths[k] = v;
        RowHeights.Clear(); foreach (var (k, v) in src.RowHeights) RowHeights[k] = v;
        Merges.Clear(); Merges.AddRange(src.Merges);
        ConditionalFormats.Clear(); ConditionalFormats.AddRange(src.ConditionalFormats);
        Validations.Clear(); Validations.AddRange(src.Validations);
        HiddenRows.Clear(); foreach (var r in src.HiddenRows) HiddenRows.Add(r);
        Filter = src.Filter;
        Charts.Clear(); Charts.AddRange(src.Charts);
        FreezeRows = src.FreezeRows; FreezeCols = src.FreezeCols; ShowGridLines = src.ShowGridLines;
        PrintArea = src.PrintArea; Protection = src.Protection;
        Sparklines.Clear(); Sparklines.AddRange(src.Sparklines);
        Pictures.Clear(); Pictures.AddRange(src.Pictures);
    }

    internal void ReplaceCells(Dictionary<long, Cell> cells)
    {
        _cells.Clear();
        foreach (var (k, v) in cells) _cells[k] = v;
    }

    internal Dictionary<long, Cell> RawCells => _cells;
}

/// <summary>Libro de cálculo: hojas, motor de cálculo y tablas dinámicas.</summary>
public sealed class Workbook
{
    public Workbook()
    {
        Engine = new CalcEngine(this);
    }

    public List<Worksheet> Sheets { get; } = new();
    public CalcEngine Engine { get; }
    public List<PivotDefinition> Pivots { get; } = new();
    public List<NamedRange> Names { get; } = new();

    /// <summary>Nombres del archivo que NovaCalc no interpreta (títulos de impresión, vínculos externos…): se guardan tal cual.</summary>
    public List<(string Name, Worksheet? Sheet, string Text, bool Hidden)> RawNames { get; } = new();

    /// <summary>Busca un nombre definido: primero el de la hoja, después el del libro.</summary>
    public NamedRange? FindName(string name, Worksheet? sheet) =>
        Names.FirstOrDefault(n => n.Sheet is not null && string.Equals(n.Sheet, sheet?.Name, StringComparison.OrdinalIgnoreCase) && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase))
        ?? Names.FirstOrDefault(n => n.Sheet is null && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase));
    public string Title { get; set; } = "";
    public string Author { get; set; } = "";

    public static Workbook CreateBlank()
    {
        var wb = new Workbook();
        wb.Sheets.Add(new Worksheet("Hoja1"));
        return wb;
    }

    public Worksheet? FindSheet(string name) =>
        Sheets.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));

    public string NextSheetName(string prefix = "Hoja")
    {
        for (var i = Sheets.Count + 1; ; i++)
            if (FindSheet(prefix + i) is null) return prefix + i;
    }

    /// <summary>Nombre válido: no vacío, máx. 31 caracteres, sin : \ / ? * [ ] y único.</summary>
    public string? ValidateSheetName(string name, Worksheet? except)
    {
        name = name.Trim();
        if (name.Length is 0 or > 31) return "El nombre debe tener entre 1 y 31 caracteres.";
        if (name.IndexOfAny(new[] { ':', '\\', '/', '?', '*', '[', ']' }) >= 0) return "El nombre no puede contener : \\ / ? * [ ]";
        if (Sheets.Any(s => s != except && string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase))) return "Ya existe una hoja con ese nombre.";
        return null;
    }
}
