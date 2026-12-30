using System.Globalization;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using NovaOffice.Calc.Engine;
using NovaOffice.Proofing;

namespace NovaOffice.Calc.Views;

/// <summary>Posiciones acumuladas de filas o columnas con tamaños por defecto y excepciones dispersas.</summary>
public sealed class Axis
{
    private readonly double _default;
    private readonly int[] _keys;
    private readonly double[] _sizes;
    private readonly double[] _prefixDelta;
    private readonly int _max;

    public Axis(double defaultSize, IReadOnlyDictionary<int, double> sizes, IEnumerable<int> hidden, int max)
    {
        _default = defaultSize;
        _max = max;
        var merged = new SortedDictionary<int, double>();
        foreach (var (k, v) in sizes) merged[k] = v;
        foreach (var h in hidden) merged[h] = 0;
        _keys = merged.Keys.ToArray();
        _sizes = merged.Values.ToArray();
        _prefixDelta = new double[_keys.Length + 1];
        for (var i = 0; i < _keys.Length; i++) _prefixDelta[i + 1] = _prefixDelta[i] + (_sizes[i] - defaultSize);
    }

    public double Size(int i)
    {
        var k = Array.BinarySearch(_keys, i);
        return k >= 0 ? _sizes[k] : _default;
    }

    public double Position(int i)
    {
        var k = Array.BinarySearch(_keys, i);
        var count = k >= 0 ? k : ~k;
        return i * _default + _prefixDelta[count];
    }

    /// <summary>Índice cuya franja contiene <paramref name="pos"/>.</summary>
    public int IndexAt(double pos)
    {
        if (pos <= 0) return 0;
        int lo = 0, hi = _max - 1;
        while (lo < hi)
        {
            var mid = lo + (hi - lo + 1) / 2;
            if (Position(mid) <= pos) lo = mid;
            else hi = mid - 1;
        }
        // Saltar índices de tamaño 0 (filas ocultas).
        while (lo < _max - 1 && Size(lo) <= 0) lo++;
        return lo;
    }
}

public enum GridHit { None, Corner, ColumnHeader, RowHeader, ColumnBorder, RowBorder, Cell, FillHandle, FilterButton, ListButton }

/// <summary>
/// Cuadrícula de NovaCalc: dibuja sólo las celdas visibles (más de un millón de filas sin coste),
/// con paneles inmovilizados, combinadas, formato condicional, desbordamiento de texto, autofiltro,
/// listas desplegables y subrayado ortográfico en celdas de texto.
/// </summary>
public sealed class SheetGrid : FrameworkElement
{
    public const double BaseHeaderHeight = 22;
    public const double BaseHeaderWidth = 46;
    private static readonly Brush GridLineBrush = Freeze(new SolidColorBrush(Color.FromRgb(0xDA, 0xDC, 0xE0)));
    private static readonly Brush HeaderBrush = Freeze(new SolidColorBrush(Color.FromRgb(0xF3, 0xF4, 0xF6)));
    private static readonly Brush HeaderSelectedBrush = Freeze(new SolidColorBrush(Color.FromRgb(0xD3, 0xE8, 0xDA)));
    private static readonly Brush HeaderTextBrush = Freeze(new SolidColorBrush(Color.FromRgb(0x44, 0x47, 0x4F)));
    private static readonly Brush SelectionFill = Freeze(new SolidColorBrush(Color.FromArgb(0x30, 0x21, 0x73, 0x46)));
    private static readonly Pen SelectionPen = FreezePen(new Pen(new SolidColorBrush(Color.FromRgb(0x21, 0x73, 0x46)), 2));
    private static readonly Pen FreezePenLine = FreezePen(new Pen(new SolidColorBrush(Color.FromRgb(0x9A, 0xA0, 0xA6)), 1.5));
    private static readonly Pen SpellPen = FreezePen(new Pen(new SolidColorBrush(Color.FromRgb(0xE0, 0x1B, 0x24)), 1));
    private static readonly Pen HeaderLinePen = FreezePen(new Pen(new SolidColorBrush(Color.FromRgb(0xC8, 0xCC, 0xD2)), 1));
    private static readonly Color[] RefColors = { Color.FromRgb(0x1A, 0x73, 0xE8), Color.FromRgb(0xD9, 0x30, 0x25), Color.FromRgb(0x7B, 0x1F, 0xA2), Color.FromRgb(0x18, 0x80, 0x38), Color.FromRgb(0xE3, 0x74, 0x00) };
    private readonly Dictionary<(string, bool, bool), Typeface> _typefaces = new();
    private readonly Dictionary<string, IReadOnlyList<(int Start, int Length)>> _spellCache = new();

    private Axis _cols = new(Worksheet.DefaultColumnWidth, new Dictionary<int, double>(), Array.Empty<int>(), CellRef.MaxCols);
    private Axis _rows = new(Worksheet.DefaultRowHeight, new Dictionary<int, double>(), Array.Empty<int>(), CellRef.MaxRows);

    // Arrastres
    private enum Drag { None, Select, ColumnResize, RowResize, Fill }
    private Drag _drag;
    private int _resizeIndex;
    private double _resizeStart;
    private double _resizeOriginal;
    private CellRef _anchor;
    private RangeRef? _fillTarget;

    public SheetGrid()
    {
        Focusable = true;
        FocusVisualStyle = null;
        ClipToBounds = true;
        SnapsToDevicePixels = true;
        Cursor = Cursors.Cross;
    }

    public Workbook? Workbook { get; set; }
    public Worksheet? Sheet { get; private set; }
    public ProofingService? Proofing { get; set; }
    public double Zoom { get; private set; } = 1;
    public double ScrollX { get; private set; }
    public double ScrollY { get; private set; }
    public RangeRef Selection { get; private set; } = RangeRef.Single(new CellRef(0, 0));
    public CellRef Active { get; private set; }
    public RangeRef? CopySource { get; set; }
    public bool IsEditing { get; set; }
    public bool ShowFormulas { get; set; }
    public bool ShowHeaders { get; set; } = true;
    public IReadOnlyList<RangeRef> ReferenceHighlights { get; set; } = Array.Empty<RangeRef>();

    /// <summary>Si es verdadero, un clic en una celda inserta su referencia en la fórmula que se edita.</summary>
    public Func<bool>? CanPickReference { get; set; }

    public event EventHandler? SelectionChanged;
    public event EventHandler? ViewChanged;
    public event EventHandler<string?>? BeginEditRequested;
    public event EventHandler<string>? CommandRequested;
    public event EventHandler<RangeRef>? ReferencePicked;
    public event EventHandler<(RangeRef Source, RangeRef Target)>? FillRequested;
    public event EventHandler<(bool Rows, int Index, double Size, double Original)>? ResizeCommitted;
    public event EventHandler<(bool Rows, int Index)>? AutoFitRequested;
    public event EventHandler<(int Column, Point Where)>? FilterButtonClicked;
    public event EventHandler<Point>? ListButtonClicked;
    public event EventHandler<(Point Where, GridHit Hit)>? ContextRequested;

    private double HeaderH => ShowHeaders ? BaseHeaderHeight * Zoom : 0;
    private double HeaderW => ShowHeaders ? BaseHeaderWidth * Math.Max(1, Zoom) : 0;
    private double FrozenWidth => Sheet is null ? 0 : _cols.Position(Sheet.FreezeCols);
    private double FrozenHeight => Sheet is null ? 0 : _rows.Position(Sheet.FreezeRows);

    private static Brush Freeze(Brush b) { b.Freeze(); return b; }
    private static Pen FreezePen(Pen p) { p.Freeze(); return p; }

    // ─────────────────────────────── Estado ───────────────────────────────

    public void SetSheet(Worksheet sheet)
    {
        Sheet = sheet;
        ScrollX = ScrollY = 0;
        _spellCache.Clear();
        RebuildAxes();
        Select(RangeRef.Single(new CellRef(sheet.FreezeRows, sheet.FreezeCols)), new CellRef(sheet.FreezeRows, sheet.FreezeCols));
    }

    public void RebuildAxes()
    {
        if (Sheet is null) return;
        _cols = new Axis(Worksheet.DefaultColumnWidth, Sheet.ColumnWidths, Array.Empty<int>(), CellRef.MaxCols);
        _rows = new Axis(Worksheet.DefaultRowHeight, Sheet.RowHeights, Sheet.HiddenRows, CellRef.MaxRows);
        InvalidateVisual();
        ViewChanged?.Invoke(this, EventArgs.Empty);
    }

    public void SetZoom(double zoom)
    {
        Zoom = Math.Clamp(Math.Round(zoom, 2), 0.25, 4);
        InvalidateVisual();
        ViewChanged?.Invoke(this, EventArgs.Empty);
    }

    public void Refresh()
    {
        _spellCache.Clear();
        InvalidateVisual();
    }

    public void Select(RangeRef range, CellRef active)
    {
        if (Sheet?.MergeAt(active) is { } merge) active = merge.TopLeft;
        range = ExpandMerges(range);
        Selection = range;
        Active = active;
        EnsureVisible(active);
        InvalidateVisual();
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    private RangeRef ExpandMerges(RangeRef range)
    {
        if (Sheet is null || Sheet.Merges.Count == 0) return range;
        bool grew;
        do
        {
            grew = false;
            foreach (var m in Sheet.Merges)
            {
                if (!m.Intersects(range)) continue;
                var union = range.Union(m);
                if (union != range) { range = union; grew = true; }
            }
        } while (grew);
        return range;
    }

    // Extensión desplazable: se amplía según el usuario se mueve (como Excel).
    public double ExtentWidth => _cols.Position(Math.Min(CellRef.MaxCols, Math.Max(UsedCols, Active.Col) + 30)) - FrozenWidth;
    public double ExtentHeight => _rows.Position(Math.Min(CellRef.MaxRows, Math.Max(UsedRows, Active.Row) + 60)) - FrozenHeight;
    public double ViewportWidth => Math.Max(0, (ActualWidth - HeaderW) / Zoom - FrozenWidth);
    public double ViewportHeight => Math.Max(0, (ActualHeight - HeaderH) / Zoom - FrozenHeight);
    private int UsedRows => Math.Max(Sheet?.UsedRange?.Row2 ?? 0, LastVisibleRow());
    private int UsedCols => Math.Max(Sheet?.UsedRange?.Col2 ?? 0, LastVisibleCol());

    public void ScrollTo(double x, double y)
    {
        ScrollX = Math.Max(0, x);
        ScrollY = Math.Max(0, y);
        InvalidateVisual();
        ViewChanged?.Invoke(this, EventArgs.Empty);
    }

    public void EnsureVisible(CellRef c)
    {
        if (Sheet is null || ActualWidth <= 0) return;
        if (c.Col >= Sheet.FreezeCols)
        {
            var left = _cols.Position(c.Col) - FrozenWidth;
            var right = left + _cols.Size(c.Col);
            if (left < ScrollX) ScrollX = left;
            else if (right > ScrollX + ViewportWidth) ScrollX = Math.Max(0, right - ViewportWidth);
        }
        if (c.Row >= Sheet.FreezeRows)
        {
            var top = _rows.Position(c.Row) - FrozenHeight;
            var bottom = top + _rows.Size(c.Row);
            if (top < ScrollY) ScrollY = top;
            else if (bottom > ScrollY + ViewportHeight) ScrollY = Math.Max(0, bottom - ViewportHeight);
        }
        ViewChanged?.Invoke(this, EventArgs.Empty);
    }

    // ─────────────────────────────── Geometría ───────────────────────────────

    private double ScreenX(int col)
    {
        var x = _cols.Position(col);
        return Sheet is not null && col >= Sheet.FreezeCols ? HeaderW + (x - ScrollX) * Zoom : HeaderW + x * Zoom;
    }

    private double ScreenY(int row)
    {
        var y = _rows.Position(row);
        return Sheet is not null && row >= Sheet.FreezeRows ? HeaderH + (y - ScrollY) * Zoom : HeaderH + y * Zoom;
    }

    public Rect CellRect(CellRef c)
    {
        if (Sheet?.MergeAt(c) is { } m) return RangeRect(m);
        return new Rect(ScreenX(c.Col), ScreenY(c.Row), _cols.Size(c.Col) * Zoom, _rows.Size(c.Row) * Zoom);
    }

    public Rect RangeRect(RangeRef r)
    {
        var x1 = ScreenX(r.Col1);
        var y1 = ScreenY(r.Row1);
        var x2 = ScreenX(r.Col2) + _cols.Size(r.Col2) * Zoom;
        var y2 = ScreenY(r.Row2) + _rows.Size(r.Row2) * Zoom;
        return new Rect(new Point(x1, y1), new Point(Math.Max(x1, x2), Math.Max(y1, y2)));
    }

    /// <summary>Posición en la hoja (sin zoom) de un punto de pantalla, para los gráficos.</summary>
    public Point SheetToScreen(double sheetX, double sheetY) =>
        new(HeaderW + (sheetX - FrozenWidth - ScrollX + FrozenWidth) * Zoom, HeaderH + (sheetY - ScrollY) * Zoom);

    public CellRef CellAt(Point p)
    {
        var sx = (p.X - HeaderW) / Zoom;
        var sy = (p.Y - HeaderH) / Zoom;
        var col = sx < FrozenWidth ? _cols.IndexAt(sx) : _cols.IndexAt(sx + ScrollX);
        var row = sy < FrozenHeight ? _rows.IndexAt(sy) : _rows.IndexAt(sy + ScrollY);
        return new CellRef(Math.Max(0, row), Math.Max(0, col));
    }

    private int FirstScrollCol() => _cols.IndexAt(FrozenWidth + ScrollX);
    private int FirstScrollRow() => _rows.IndexAt(FrozenHeight + ScrollY);
    private int LastVisibleCol() => ActualWidth <= 0 ? 20 : _cols.IndexAt(FrozenWidth + ScrollX + ViewportWidth) + 1;
    private int LastVisibleRow() => ActualHeight <= 0 ? 40 : _rows.IndexAt(FrozenHeight + ScrollY + ViewportHeight) + 1;

    public GridHit HitTest(Point p, out CellRef cell, out int index)
    {
        cell = CellAt(p);
        index = -1;
        if (Sheet is null) return GridHit.None;
        if (ShowHeaders && p.X < HeaderW && p.Y < HeaderH) return GridHit.Corner;
        if (ShowHeaders && p.Y < HeaderH)
        {
            // Borde derecho de la columna (±4 px) para cambiar el ancho.
            var right = ScreenX(cell.Col) + _cols.Size(cell.Col) * Zoom;
            var left = ScreenX(cell.Col);
            if (Math.Abs(p.X - right) <= 4) { index = cell.Col; return GridHit.ColumnBorder; }
            if (Math.Abs(p.X - left) <= 4 && cell.Col > 0) { index = cell.Col - 1; return GridHit.ColumnBorder; }
            index = cell.Col;
            return GridHit.ColumnHeader;
        }
        if (ShowHeaders && p.X < HeaderW)
        {
            var bottom = ScreenY(cell.Row) + _rows.Size(cell.Row) * Zoom;
            var top = ScreenY(cell.Row);
            if (Math.Abs(p.Y - bottom) <= 3) { index = cell.Row; return GridHit.RowBorder; }
            if (Math.Abs(p.Y - top) <= 3 && cell.Row > 0) { index = cell.Row - 1; return GridHit.RowBorder; }
            index = cell.Row;
            return GridHit.RowHeader;
        }
        var sel = RangeRect(Selection);
        if (new Rect(sel.Right - 4, sel.Bottom - 4, 8, 8).Contains(p)) return GridHit.FillHandle;
        if (Sheet.Filter is { } f && cell.Row == f.Range.Row1 && cell.Col >= f.Range.Col1 && cell.Col <= f.Range.Col2)
        {
            var r = CellRect(cell);
            if (p.X >= r.Right - 16 * Zoom) { index = cell.Col; return GridHit.FilterButton; }
        }
        if (cell == Active && Workbook is not null && SheetOps.ValidationAt(Sheet, cell) is { Kind: ValidationKind.List })
        {
            var r = CellRect(cell);
            if (p.X >= r.Right && p.X <= r.Right + 16) return GridHit.ListButton;
        }
        return GridHit.Cell;
    }

    // ─────────────────────────────── Dibujo ───────────────────────────────

    protected override void OnRender(DrawingContext dc)
    {
        dc.DrawRectangle(Brushes.White, null, new Rect(RenderSize));
        if (Sheet is null) return;

        var fc = Sheet.FreezeCols;
        var fr = Sheet.FreezeRows;
        var lastCol = LastVisibleCol();
        var lastRow = LastVisibleRow();
        var bodyLeft = HeaderW + FrozenWidth * Zoom;
        var bodyTop = HeaderH + FrozenHeight * Zoom;

        // Cuatro zonas: inmovilizada (arriba-izquierda), fila superior, columna izquierda y zona desplazable.
        DrawRegion(dc, FirstScrollRow(), lastRow, FirstScrollCol(), lastCol, new Rect(new Point(bodyLeft, bodyTop), new Point(ActualWidth, ActualHeight)));
        if (fr > 0) DrawRegion(dc, 0, fr - 1, FirstScrollCol(), lastCol, new Rect(new Point(bodyLeft, HeaderH), new Point(ActualWidth, bodyTop)));
        if (fc > 0) DrawRegion(dc, FirstScrollRow(), lastRow, 0, fc - 1, new Rect(new Point(HeaderW, bodyTop), new Point(bodyLeft, ActualHeight)));
        if (fr > 0 && fc > 0) DrawRegion(dc, 0, fr - 1, 0, fc - 1, new Rect(new Point(HeaderW, HeaderH), new Point(bodyLeft, bodyTop)));

        DrawOverlays(dc);
        if (ShowHeaders) DrawHeaders(dc, lastRow, lastCol);

        if (fr > 0) dc.DrawLine(FreezePenLine, new Point(0, bodyTop), new Point(ActualWidth, bodyTop));
        if (fc > 0) dc.DrawLine(FreezePenLine, new Point(bodyLeft, 0), new Point(bodyLeft, ActualHeight));
    }

    private void DrawRegion(DrawingContext dc, int r1, int r2, int c1, int c2, Rect clip)
    {
        if (clip.Width <= 0 || clip.Height <= 0 || Sheet is null) return;
        dc.PushClip(new RectangleGeometry(clip));
        var sheet = Sheet;
        var pixelsPerDip = VisualTreeHelper.GetDpi(this).PixelsPerDip;

        // 1) Rellenos
        for (var r = r1; r <= r2; r++)
        {
            if (_rows.Size(r) <= 0) continue;
            for (var c = c1; c <= c2; c++)
            {
                var cell = sheet.Get(new CellRef(r, c));
                var fill = SheetOps.ConditionalStyle(sheet, new CellRef(r, c))?.Fill ?? cell?.Style.Fill;
                if (fill is null || sheet.MergeAt(new CellRef(r, c)) is not null) continue;
                dc.DrawRectangle(BrushFor(fill), null, new Rect(ScreenX(c), ScreenY(r), _cols.Size(c) * Zoom, _rows.Size(r) * Zoom));
            }
        }

        // 2) Cuadrícula
        if (sheet.ShowGridLines)
        {
            var pen = new Pen(GridLineBrush, 1);
            pen.Freeze();
            for (var c = c1; c <= c2 + 1; c++)
            {
                var x = Math.Round(ScreenX(c)) + 0.5;
                dc.DrawLine(pen, new Point(x, clip.Top), new Point(x, clip.Bottom));
            }
            for (var r = r1; r <= r2 + 1; r++)
            {
                if (r < CellRef.MaxRows && _rows.Size(r) <= 0) continue;
                var y = Math.Round(ScreenY(r)) + 0.5;
                dc.DrawLine(pen, new Point(clip.Left, y), new Point(clip.Right, y));
            }
        }

        // 3) Combinadas (tapan la cuadrícula interior)
        var visible = new RangeRef(r1, c1, Math.Max(r1, r2), Math.Max(c1, c2));
        foreach (var m in sheet.Merges.Where(m => m.Intersects(visible)))
        {
            var cell = sheet.Get(m.TopLeft);
            var fill = SheetOps.ConditionalStyle(sheet, m.TopLeft)?.Fill ?? cell?.Style.Fill;
            var rect = RangeRect(m);
            dc.DrawRectangle(fill is null ? Brushes.White : BrushFor(fill), sheet.ShowGridLines ? new Pen(GridLineBrush, 1) : null, rect);
            if (cell is not null) DrawCellText(dc, sheet, m.TopLeft, cell, rect, rect, pixelsPerDip);
        }

        // 4) Texto (con desbordamiento a la derecha sobre celdas vacías)
        for (var r = r1; r <= r2; r++)
        {
            if (_rows.Size(r) <= 0) continue;
            for (var c = c1; c <= c2; c++)
            {
                var at = new CellRef(r, c);
                var cell = sheet.Get(at);
                if (cell?.Value is null && cell?.Formula is null) continue;
                if (sheet.MergeAt(at) is not null) continue;
                var rect = new Rect(ScreenX(c), ScreenY(r), _cols.Size(c) * Zoom, _rows.Size(r) * Zoom);
                var textRect = rect;
                if (cell.Value is string && !cell.Style.Wrap && cell.Style.HAlign is HAlign.General or HAlign.Left && !ShowFormulas)
                {
                    var right = c;
                    while (right - c < 12 && right + 1 < CellRef.MaxCols && IsEmpty(sheet, new CellRef(r, right + 1))) right++;
                    if (right > c) textRect = new Rect(rect.Left, rect.Top, ScreenX(right) + _cols.Size(right) * Zoom - rect.Left, rect.Height);
                }
                DrawCellText(dc, sheet, at, cell, rect, textRect, pixelsPerDip);
            }
        }

        foreach (var spark in sheet.Sparklines)
            if (visible.Contains(spark.Cell) && _rows.Size(spark.Cell.Row) > 0) DrawSparkline(dc, Workbook, sheet, spark, CellRect(spark.Cell));

        // 5) Bordes
        for (var r = r1; r <= r2; r++)
        for (var c = c1; c <= c2; c++)
        {
            var at = new CellRef(r, c);
            if (sheet.Get(at) is not { Style.Borders: not Borders.None } cell) continue;
            var rect = CellRect(at);
            var pen = new Pen(BrushFor(cell.Style.BorderColor), 1);
            var b = cell.Style.Borders;
            if (b.HasFlag(Borders.Top)) dc.DrawLine(pen, rect.TopLeft, rect.TopRight);
            if (b.HasFlag(Borders.Bottom)) dc.DrawLine(pen, rect.BottomLeft, rect.BottomRight);
            if (b.HasFlag(Borders.Left)) dc.DrawLine(pen, rect.TopLeft, rect.BottomLeft);
            if (b.HasFlag(Borders.Right)) dc.DrawLine(pen, rect.TopRight, rect.BottomRight);
        }

        // 6) Botones de autofiltro
        if (sheet.Filter is { } f && f.Range.Row1 >= r1 && f.Range.Row1 <= r2)
        {
            for (var c = Math.Max(c1, f.Range.Col1); c <= Math.Min(c2, f.Range.Col2); c++)
            {
                var rect = CellRect(new CellRef(f.Range.Row1, c));
                var active = f.HiddenValues.TryGetValue(c, out var h) && h.Count > 0;
                var button = new Rect(rect.Right - 16 * Zoom, rect.Top + 2, 14 * Zoom, rect.Height - 4);
                dc.DrawRectangle(active ? HeaderSelectedBrush : HeaderBrush, HeaderLinePen, button);
                DrawGlyph(dc, active ? "" : "", button, 9 * Zoom, pixelsPerDip);
            }
        }
        dc.Pop();
    }

    /// <summary>Dibuja un minigráfico (línea, columnas o ganancia/pérdida) dentro de su celda.</summary>
    internal static void DrawSparkline(DrawingContext dc, Workbook? workbook, Worksheet sheet, Sparkline spark, Rect cell)
    {
        var source = spark.DataSheet is null ? sheet : workbook?.FindSheet(spark.DataSheet);
        if (source is null || spark.Data.Count > 100_000 || cell.Width < 6 || cell.Height < 6) return;
        var values = spark.Data.Cells().Select(c => source.ValueAt(c) as double?).ToList();
        var numbers = values.OfType<double>().ToList();
        if (numbers.Count == 0) return;
        var area = new Rect(cell.Left + 3, cell.Top + 3, cell.Width - 6, cell.Height - 6);
        var brush = BrushFor(spark.Color);
        if (spark.Kind == SparklineKind.Line)
        {
            double min = numbers.Min(), max = numbers.Max();
            var pen = new Pen(brush, 1.5) { LineJoin = PenLineJoin.Round };
            Point? previous = null;
            for (var i = 0; i < values.Count; i++)
            {
                if (values[i] is not { } v) { previous = null; continue; }
                var point = new Point(area.Left + (values.Count == 1 ? 0.5 : i / (double)(values.Count - 1)) * area.Width,
                    max == min ? area.Top + area.Height / 2 : area.Bottom - (v - min) / (max - min) * area.Height);
                if (previous is { } from) dc.DrawLine(pen, from, point);
                else if (i + 1 >= values.Count || values[i + 1] is null) dc.DrawEllipse(brush, null, point, 1.5, 1.5);
                previous = point;
            }
            return;
        }
        var winLoss = spark.Kind == SparklineKind.WinLoss;
        double Level(double v) => winLoss ? Math.Sign(v) : v;
        double low = Math.Min(0, numbers.Min(Level)), high = Math.Max(0, numbers.Max(Level));
        if (high == low) return;
        var zero = area.Bottom - (0 - low) / (high - low) * area.Height;
        var step = area.Width / values.Count;
        for (var i = 0; i < values.Count; i++)
        {
            if (values[i] is not { } v || v == 0) continue;
            var y = area.Bottom - (Level(v) - low) / (high - low) * area.Height;
            dc.DrawRectangle(v < 0 ? BrushFor("#C00000") : brush, null, new Rect(area.Left + i * step + step * 0.1, Math.Min(y, zero), Math.Max(0.5, step * 0.8), Math.Max(0.5, Math.Abs(zero - y))));
        }
    }

    /// <summary>Imagen de los bytes de un archivo; null si Windows no la sabe dibujar.</summary>
    internal static System.Windows.Media.Imaging.BitmapSource? LoadImage(byte[] bytes)
    {
        try
        {
            var image = new System.Windows.Media.Imaging.BitmapImage();
            image.BeginInit();
            image.CacheOption = System.Windows.Media.Imaging.BitmapCacheOption.OnLoad;
            image.StreamSource = new MemoryStream(bytes);
            image.EndInit();
            image.Freeze();
            return image;
        }
        catch (Exception ex) when (ex is NotSupportedException or IOException or ArgumentException or InvalidOperationException or System.Runtime.InteropServices.COMException or OverflowException)
        {
            return null;
        }
    }

    private static bool IsEmpty(Worksheet sheet, CellRef c) => sheet.Get(c) is not { Value: not null } && sheet.MergeAt(c) is null;

    private void DrawCellText(DrawingContext dc, Worksheet sheet, CellRef at, Cell cell, Rect cellRect, Rect textRect, double ppd)
    {
        var style = cell.Style;
        var conditional = SheetOps.ConditionalStyle(sheet, at);
        string text;
        string? color;
        bool rightAlign;
        if (ShowFormulas && cell.Formula is not null)
        {
            text = Engine.Formulas.CalcEngine.EditText(cell);
            color = null;
            rightAlign = false;
        }
        else
        {
            var formatted = NumberFormatter.Format(cell.Value, style.NumberFormat);
            text = formatted.Text;
            color = formatted.Color;
            rightAlign = formatted.AlignRight;
        }
        if (text.Length == 0) return;

        var typeface = TypefaceFor(style.FontFamily, style.Bold, style.Italic);
        var brush = BrushFor(conditional?.FontColor ?? color ?? style.FontColor);
        var size = Math.Max(1, style.FontSize * 96 / 72 * Zoom);
        var ft = new FormattedText(text, CultureInfo.CurrentCulture, FlowDirection.LeftToRight, typeface, size, brush, ppd)
        {
            Trimming = TextTrimming.None,
        };
        var decorations = new TextDecorationCollection();
        if (style.Underline) decorations.Add(TextDecorations.Underline);
        if (style.Strike) decorations.Add(TextDecorations.Strikethrough);
        if (decorations.Count > 0) ft.SetTextDecorations(decorations);

        const double pad = 3;
        if (style.Wrap)
        {
            ft.MaxTextWidth = Math.Max(1, cellRect.Width - 2 * pad);
            ft.TextAlignment = style.HAlign switch { HAlign.Center => TextAlignment.Center, HAlign.Right => TextAlignment.Right, _ => TextAlignment.Left };
        }

        // Números que no caben: ### como Excel.
        if (cell.Value is double && !style.Wrap && ft.Width > cellRect.Width - 2 * pad && !ShowFormulas)
        {
            var hashes = new string('#', Math.Max(1, (int)((cellRect.Width - 2 * pad) / Math.Max(1, ft.Width / Math.Max(1, text.Length)))));
            ft = new FormattedText(hashes, CultureInfo.CurrentCulture, FlowDirection.LeftToRight, typeface, size, brush, ppd);
        }

        var align = style.HAlign switch
        {
            HAlign.Left => TextAlignment.Left,
            HAlign.Center => TextAlignment.Center,
            HAlign.Right => TextAlignment.Right,
            _ => cell.Value is bool or CalcError ? TextAlignment.Center : rightAlign ? TextAlignment.Right : TextAlignment.Left,
        };

        var width = style.Wrap ? ft.MaxTextWidth : ft.Width;
        double x = align switch
        {
            TextAlignment.Right => cellRect.Right - pad - width,
            TextAlignment.Center => cellRect.Left + (cellRect.Width - width) / 2,
            _ => cellRect.Left + pad,
        };
        if (style.Wrap) x = cellRect.Left + pad;
        double y = style.VAlign switch
        {
            VAlign.Top => cellRect.Top + 1,
            VAlign.Center => cellRect.Top + (cellRect.Height - ft.Height) / 2,
            _ => cellRect.Bottom - ft.Height - 1,
        };

        var clip = textRect;
        if (textRect.Width > cellRect.Width)
        {
            // Desbordamiento: tapar la cuadrícula bajo el texto.
            var extraWidth = Math.Min(ft.Width - cellRect.Width + 2 * pad, textRect.Right - cellRect.Right) - 1;
            if (extraWidth > 0 && cellRect.Height > 1)
                dc.DrawRectangle(Brushes.White, null, new Rect(cellRect.Right + 0.5, cellRect.Top + 1, extraWidth, cellRect.Height - 1));
        }
        dc.PushClip(new RectangleGeometry(clip));
        dc.DrawText(ft, new Point(x, y));

        // Ortografía en celdas de texto escritas (no en resultados de fórmulas).
        if (Proofing is { SpellCheckEnabled: true } && cell.Formula is null && cell.Value is string s && !ShowFormulas)
        {
            foreach (var (start, length) in SpellErrors(s))
            {
                if (start + length > ft.Text.Length) continue;
                var geometry = ft.BuildHighlightGeometry(new Point(x, y), start, length);
                if (geometry is null) continue;
                DrawWave(dc, geometry.Bounds.Left, geometry.Bounds.Right, geometry.Bounds.Bottom - 1);
            }
        }
        dc.Pop();
    }

    private IReadOnlyList<(int, int)> SpellErrors(string text)
    {
        if (_spellCache.TryGetValue(text, out var cached)) return cached;
        var proofing = Proofing!;
        var list = TextTokenizer.Words(text).Where(w => !proofing.IsWordCorrect(w.Text)).Select(w => (w.Start, w.Length)).ToList();
        if (_spellCache.Count > 5000) _spellCache.Clear();
        _spellCache[text] = list;
        return list;
    }

    private static void DrawWave(DrawingContext dc, double x1, double x2, double y)
    {
        if (x2 - x1 < 2) return;
        var g = new StreamGeometry();
        using (var ctx = g.Open())
        {
            ctx.BeginFigure(new Point(x1, y), false, false);
            var up = true;
            for (var x = x1 + 2; x <= x2; x += 2) { ctx.LineTo(new Point(x, up ? y - 2 : y), true, true); up = !up; }
        }
        g.Freeze();
        dc.DrawGeometry(null, SpellPen, g);
    }

    private void DrawOverlays(DrawingContext dc)
    {
        if (Sheet is null) return;
        var body = new Rect(new Point(HeaderW, HeaderH), new Point(Math.Max(HeaderW, ActualWidth), Math.Max(HeaderH, ActualHeight)));
        dc.PushClip(new RectangleGeometry(body));

        var colorIndex = 0;
        foreach (var r in ReferenceHighlights)
        {
            var color = RefColors[colorIndex++ % RefColors.Length];
            var rect = RangeRect(r);
            dc.DrawRectangle(new SolidColorBrush(Color.FromArgb(0x22, color.R, color.G, color.B)), new Pen(new SolidColorBrush(color), 1.5), rect);
        }

        var sel = RangeRect(Selection);
        if (!Selection.IsSingleCell)
        {
            var activeRect = CellRect(Active);
            var geometry = new CombinedGeometry(GeometryCombineMode.Exclude, new RectangleGeometry(sel), new RectangleGeometry(activeRect));
            dc.DrawGeometry(SelectionFill, null, geometry);
        }
        dc.DrawRectangle(null, SelectionPen, sel);
        if (!IsEditing) dc.DrawRectangle(SelectionPen.Brush, new Pen(Brushes.White, 1), new Rect(sel.Right - 3.5, sel.Bottom - 3.5, 7, 7));

        if (_fillTarget is { } fill)
        {
            var dashed = new Pen(Brushes.DimGray, 1) { DashStyle = DashStyles.Dash };
            dc.DrawRectangle(null, dashed, RangeRect(fill));
        }

        if (CopySource is { } copy)
        {
            var marching = new Pen(SelectionPen.Brush, 1.5) { DashStyle = new DashStyle(new double[] { 3, 2 }, 0) };
            dc.DrawRectangle(null, marching, RangeRect(copy));
        }

        // Flecha de lista desplegable junto a la celda activa.
        if (Workbook is not null && SheetOps.ValidationAt(Sheet, Active) is { Kind: ValidationKind.List } && !IsEditing)
        {
            var r = CellRect(Active);
            var button = new Rect(r.Right + 1, r.Top, 16, Math.Min(r.Height, 22));
            dc.DrawRectangle(HeaderBrush, HeaderLinePen, button);
            DrawGlyph(dc, "", button, 9, VisualTreeHelper.GetDpi(this).PixelsPerDip);
        }
        dc.Pop();
    }

    private void DrawHeaders(DrawingContext dc, int lastRow, int lastCol)
    {
        if (Sheet is null) return;
        var ppd = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        var typeface = TypefaceFor("Segoe UI", false, false);
        var fontSize = 11.5 * Math.Max(0.8, Math.Min(Zoom, 1.6));

        dc.DrawRectangle(HeaderBrush, null, new Rect(0, 0, ActualWidth, HeaderH));
        dc.DrawRectangle(HeaderBrush, null, new Rect(0, 0, HeaderW, ActualHeight));

        void ColumnHeader(int c, Rect clip)
        {
            var x = ScreenX(c);
            var w = _cols.Size(c) * Zoom;
            if (w <= 0) return;
            var rect = new Rect(x, 0, w, HeaderH);
            if (!rect.IntersectsWith(clip)) return;
            var selected = c >= Selection.Col1 && c <= Selection.Col2;
            if (selected) dc.DrawRectangle(HeaderSelectedBrush, null, rect);
            dc.DrawLine(HeaderLinePen, new Point(x + w + 0.5, 0), new Point(x + w + 0.5, HeaderH));
            var ft = new FormattedText(CellRef.ColumnName(c), CultureInfo.CurrentCulture, FlowDirection.LeftToRight, typeface, fontSize,
                selected ? SelectionPen.Brush : HeaderTextBrush, ppd);
            dc.DrawText(ft, new Point(x + (w - ft.Width) / 2, (HeaderH - ft.Height) / 2));
        }

        void RowHeader(int r, Rect clip)
        {
            var y = ScreenY(r);
            var h = _rows.Size(r) * Zoom;
            if (h <= 0) return;
            var rect = new Rect(0, y, HeaderW, h);
            if (!rect.IntersectsWith(clip)) return;
            var selected = r >= Selection.Row1 && r <= Selection.Row2;
            if (selected) dc.DrawRectangle(HeaderSelectedBrush, null, rect);
            dc.DrawLine(HeaderLinePen, new Point(0, y + h + 0.5), new Point(HeaderW, y + h + 0.5));
            var ft = new FormattedText((r + 1).ToString(CultureInfo.InvariantCulture), CultureInfo.CurrentCulture, FlowDirection.LeftToRight, typeface, fontSize,
                selected ? SelectionPen.Brush : HeaderTextBrush, ppd);
            dc.DrawText(ft, new Point((HeaderW - ft.Width) / 2, y + (h - ft.Height) / 2));
        }

        var colClip = new Rect(HeaderW + FrozenWidth * Zoom, 0, Math.Max(0, ActualWidth - HeaderW - FrozenWidth * Zoom), HeaderH);
        dc.PushClip(new RectangleGeometry(colClip));
        for (var c = FirstScrollCol(); c <= lastCol; c++) ColumnHeader(c, colClip);
        dc.Pop();
        var frozenColClip = new Rect(HeaderW, 0, FrozenWidth * Zoom, HeaderH);
        for (var c = 0; c < Sheet.FreezeCols; c++) ColumnHeader(c, frozenColClip);

        var rowClip = new Rect(0, HeaderH + FrozenHeight * Zoom, HeaderW, Math.Max(0, ActualHeight - HeaderH - FrozenHeight * Zoom));
        dc.PushClip(new RectangleGeometry(rowClip));
        for (var r = FirstScrollRow(); r <= lastRow; r++) RowHeader(r, rowClip);
        dc.Pop();
        var frozenRowClip = new Rect(0, HeaderH, HeaderW, FrozenHeight * Zoom);
        for (var r = 0; r < Sheet.FreezeRows; r++) RowHeader(r, frozenRowClip);

        dc.DrawLine(HeaderLinePen, new Point(0, HeaderH - 0.5), new Point(ActualWidth, HeaderH - 0.5));
        dc.DrawLine(HeaderLinePen, new Point(HeaderW - 0.5, 0), new Point(HeaderW - 0.5, ActualHeight));
        // Esquina: seleccionar todo
        var corner = new StreamGeometry();
        using (var ctx = corner.Open())
        {
            ctx.BeginFigure(new Point(HeaderW - 4, HeaderH - 12), true, true);
            ctx.LineTo(new Point(HeaderW - 4, HeaderH - 4), true, false);
            ctx.LineTo(new Point(HeaderW - 12, HeaderH - 4), true, false);
        }
        dc.DrawGeometry(Brushes.DarkGray, null, corner);
    }

    private static void DrawGlyph(DrawingContext dc, string glyph, Rect box, double size, double ppd)
    {
        var ft = new FormattedText(glyph, CultureInfo.CurrentCulture, FlowDirection.LeftToRight,
            new Typeface(new FontFamily("Segoe Fluent Icons, Segoe MDL2 Assets"), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal), size, Brushes.DimGray, ppd);
        dc.DrawText(ft, new Point(box.Left + (box.Width - ft.Width) / 2, box.Top + (box.Height - ft.Height) / 2));
    }

    private Typeface TypefaceFor(string family, bool bold, bool italic)
    {
        if (_typefaces.TryGetValue((family, bold, italic), out var t)) return t;
        t = new Typeface(new FontFamily(family), italic ? FontStyles.Italic : FontStyles.Normal, bold ? FontWeights.Bold : FontWeights.Normal, FontStretches.Normal);
        _typefaces[(family, bold, italic)] = t;
        return t;
    }

    private static readonly Dictionary<string, SolidColorBrush> Brushes2 = new(StringComparer.OrdinalIgnoreCase);

    public static SolidColorBrush BrushFor(string hex)
    {
        if (Brushes2.TryGetValue(hex, out var b)) return b;
        try { b = new SolidColorBrush((Color)ColorConverter.ConvertFromString(hex)); }
        catch (FormatException) { b = new SolidColorBrush(Colors.Black); }
        b.Freeze();
        Brushes2[hex] = b;
        return b;
    }

    /// <summary>Ancho necesario para el contenido de una columna (doble clic en el borde).</summary>
    public double MeasureColumn(int col)
    {
        if (Sheet is null) return Worksheet.DefaultColumnWidth;
        var ppd = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        var max = 20.0;
        foreach (var (at, cell) in Sheet.Cells)
        {
            if (at.Col != col || Sheet.MergeAt(at) is not null) continue;
            var text = NumberFormatter.Format(cell.Value, cell.Style.NumberFormat).Text;
            if (text.Length == 0) continue;
            var ft = new FormattedText(text, CultureInfo.CurrentCulture, FlowDirection.LeftToRight,
                TypefaceFor(cell.Style.FontFamily, cell.Style.Bold, cell.Style.Italic), cell.Style.FontSize * 96 / 72, Brushes.Black, ppd);
            max = Math.Max(max, ft.Width + 10);
        }
        return Math.Min(600, Math.Ceiling(max));
    }

    // ─────────────────────────────── Ratón ───────────────────────────────

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        Focus();
        var p = e.GetPosition(this);
        var hit = HitTest(p, out var cell, out var index);
        var shift = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);

        switch (hit)
        {
            case GridHit.Corner:
                Select(new RangeRef(0, 0, CellRef.MaxRows - 1, CellRef.MaxCols - 1), new CellRef(0, 0));
                break;
            case GridHit.ColumnBorder:
                if (e.ClickCount == 2) { AutoFitRequested?.Invoke(this, (false, index)); break; }
                StartResize(Drag.ColumnResize, index, p.X, _cols.Size(index));
                break;
            case GridHit.RowBorder:
                if (e.ClickCount == 2) { AutoFitRequested?.Invoke(this, (true, index)); break; }
                StartResize(Drag.RowResize, index, p.Y, _rows.Size(index));
                break;
            case GridHit.ColumnHeader:
                var c1 = shift ? Math.Min(_anchor.Col, index) : index;
                var c2 = shift ? Math.Max(_anchor.Col, index) : index;
                if (!shift) _anchor = new CellRef(0, index);
                Select(new RangeRef(0, c1, CellRef.MaxRows - 1, c2), new CellRef(FirstScrollRow(), index));
                break;
            case GridHit.RowHeader:
                var r1 = shift ? Math.Min(_anchor.Row, index) : index;
                var r2 = shift ? Math.Max(_anchor.Row, index) : index;
                if (!shift) _anchor = new CellRef(index, 0);
                Select(new RangeRef(r1, 0, r2, CellRef.MaxCols - 1), new CellRef(index, FirstScrollCol()));
                break;
            case GridHit.FillHandle:
                _drag = Drag.Fill;
                CaptureMouse();
                break;
            case GridHit.FilterButton:
                FilterButtonClicked?.Invoke(this, (index, PointToScreen(p)));
                break;
            case GridHit.ListButton:
                ListButtonClicked?.Invoke(this, PointToScreen(new Point(CellRect(Active).Left, CellRect(Active).Bottom)));
                break;
            case GridHit.Cell:
                if (CanPickReference?.Invoke() == true)
                {
                    _drag = Drag.Select;
                    _anchor = cell;
                    ReferencePicked?.Invoke(this, RangeRef.Single(cell));
                    CaptureMouse();
                    break;
                }
                if (e.ClickCount == 2)
                {
                    BeginEditRequested?.Invoke(this, null);
                    break;
                }
                if (shift) Select(new RangeRef(Active, cell), Active);
                else
                {
                    _anchor = cell;
                    Select(RangeRef.Single(cell), cell);
                }
                _drag = Drag.Select;
                CaptureMouse();
                break;
        }
        e.Handled = true;
    }

    private void StartResize(Drag kind, int index, double start, double original)
    {
        _drag = kind;
        _resizeIndex = index;
        _resizeStart = start;
        _resizeOriginal = original;
        CaptureMouse();
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        var p = e.GetPosition(this);
        switch (_drag)
        {
            case Drag.None:
                Cursor = HitTest(p, out _, out _) switch
                {
                    GridHit.ColumnBorder => Cursors.SizeWE,
                    GridHit.RowBorder => Cursors.SizeNS,
                    GridHit.FillHandle => Cursors.Cross,
                    GridHit.ColumnHeader or GridHit.RowHeader or GridHit.FilterButton or GridHit.ListButton or GridHit.Corner => Cursors.Hand,
                    _ => Cursors.Cross,
                };
                break;
            case Drag.Select:
            {
                AutoScroll(p);
                var cell = CellAt(p);
                if (CanPickReference?.Invoke() == true)
                {
                    ReferencePicked?.Invoke(this, new RangeRef(_anchor, cell));
                    break;
                }
                var range = new RangeRef(_anchor, cell);
                if (range != Selection) Select(range, _anchor);
                break;
            }
            case Drag.ColumnResize when Sheet is not null:
                Sheet.ColumnWidths[_resizeIndex] = Math.Max(0, _resizeOriginal + (p.X - _resizeStart) / Zoom);
                RebuildAxes();
                break;
            case Drag.RowResize when Sheet is not null:
                Sheet.RowHeights[_resizeIndex] = Math.Max(0, _resizeOriginal + (p.Y - _resizeStart) / Zoom);
                RebuildAxes();
                break;
            case Drag.Fill:
            {
                AutoScroll(p);
                var cell = CellAt(p);
                var s = Selection;
                // Rellenar en la dirección con mayor desplazamiento.
                var down = cell.Row - s.Row2;
                var up = s.Row1 - cell.Row;
                var right = cell.Col - s.Col2;
                var left = s.Col1 - cell.Col;
                var best = Math.Max(Math.Max(down, up), Math.Max(right, left));
                _fillTarget = best <= 0 ? null
                    : best == down ? new RangeRef(s.Row1, s.Col1, cell.Row, s.Col2)
                    : best == up ? new RangeRef(cell.Row, s.Col1, s.Row2, s.Col2)
                    : best == right ? new RangeRef(s.Row1, s.Col1, s.Row2, cell.Col)
                    : new RangeRef(s.Row1, cell.Col, s.Row2, s.Col2);
                InvalidateVisual();
                break;
            }
        }
    }

    private void AutoScroll(Point p)
    {
        var changed = false;
        if (p.Y > ActualHeight - 4) { ScrollY += Worksheet.DefaultRowHeight; changed = true; }
        else if (p.Y < HeaderH + FrozenHeight * Zoom && ScrollY > 0) { ScrollY = Math.Max(0, ScrollY - Worksheet.DefaultRowHeight); changed = true; }
        if (p.X > ActualWidth - 4) { ScrollX += Worksheet.DefaultColumnWidth / 2; changed = true; }
        else if (p.X < HeaderW + FrozenWidth * Zoom && ScrollX > 0) { ScrollX = Math.Max(0, ScrollX - Worksheet.DefaultColumnWidth / 2); changed = true; }
        if (changed) ViewChanged?.Invoke(this, EventArgs.Empty);
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
    {
        var drag = _drag;
        _drag = Drag.None;
        ReleaseMouseCapture();
        switch (drag)
        {
            case Drag.ColumnResize:
                ResizeCommitted?.Invoke(this, (false, _resizeIndex, _cols.Size(_resizeIndex), _resizeOriginal));
                break;
            case Drag.RowResize:
                ResizeCommitted?.Invoke(this, (true, _resizeIndex, _rows.Size(_resizeIndex), _resizeOriginal));
                break;
            case Drag.Fill when _fillTarget is { } target:
                _fillTarget = null;
                FillRequested?.Invoke(this, (Selection, target));
                break;
        }
        _fillTarget = null;
        InvalidateVisual();
    }

    protected override void OnMouseRightButtonDown(MouseButtonEventArgs e)
    {
        Focus();
        var p = e.GetPosition(this);
        var hit = HitTest(p, out var cell, out _);
        if (hit == GridHit.Cell && !Selection.Contains(cell)) Select(RangeRef.Single(cell), cell);
        ContextRequested?.Invoke(this, (p, hit));
        e.Handled = true;
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control))
            SetZoom(Zoom + (e.Delta > 0 ? 0.1 : -0.1));
        else if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift))
            ScrollTo(ScrollX - e.Delta / 120.0 * Worksheet.DefaultColumnWidth, ScrollY);
        else
            ScrollTo(ScrollX, ScrollY - e.Delta / 120.0 * 3 * Worksheet.DefaultRowHeight);
        e.Handled = true;
    }

    // ─────────────────────────────── Teclado ───────────────────────────────

    protected override void OnKeyDown(KeyEventArgs e)
    {
        var ctrl = Keyboard.Modifiers.HasFlag(ModifierKeys.Control);
        var shift = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);
        var key = e.Key == Key.System ? e.SystemKey : e.Key;

        switch (key)
        {
            case Key.Up: Move(-1, 0, shift, ctrl); break;
            case Key.Down: Move(1, 0, shift, ctrl); break;
            case Key.Left: Move(0, -1, shift, ctrl); break;
            case Key.Right: Move(0, 1, shift, ctrl); break;
            case Key.Enter: MoveWithin(shift ? -1 : 1, 0); break;
            case Key.Tab: MoveWithin(0, shift ? -1 : 1); break;
            case Key.PageDown: Move((int)(ViewportHeight / Worksheet.DefaultRowHeight), 0, shift, false); break;
            case Key.PageUp: Move(-(int)(ViewportHeight / Worksheet.DefaultRowHeight), 0, shift, false); break;
            case Key.Home when ctrl: Select(RangeRef.Single(new CellRef(0, 0)), new CellRef(0, 0)); break;
            case Key.Home: Select(RangeRef.Single(new CellRef(Active.Row, 0)), new CellRef(Active.Row, 0)); break;
            case Key.End when ctrl:
                var used = Sheet?.UsedRange?.BottomRight ?? new CellRef(0, 0);
                Select(RangeRef.Single(used), used);
                break;
            case Key.F2: BeginEditRequested?.Invoke(this, null); break;
            case Key.Delete: CommandRequested?.Invoke(this, "clear"); break;
            case Key.Back: BeginEditRequested?.Invoke(this, ""); break;
            case Key.Escape: CopySource = null; InvalidateVisual(); break;
            case Key.A when ctrl: Select(new RangeRef(0, 0, CellRef.MaxRows - 1, CellRef.MaxCols - 1), Active); break;
            case Key.C when ctrl: CommandRequested?.Invoke(this, "copy"); break;
            case Key.X when ctrl: CommandRequested?.Invoke(this, "cut"); break;
            case Key.V when ctrl: CommandRequested?.Invoke(this, shift ? "pastevalues" : "paste"); break;
            case Key.D when ctrl: CommandRequested?.Invoke(this, "filldown"); break;
            case Key.R when ctrl: CommandRequested?.Invoke(this, "fillright"); break;
            case Key.B when ctrl: CommandRequested?.Invoke(this, "bold"); break;
            case Key.I when ctrl: CommandRequested?.Invoke(this, "italic"); break;
            case Key.U when ctrl: CommandRequested?.Invoke(this, "underline"); break;
            case Key.D1 when ctrl: CommandRequested?.Invoke(this, "formatcells"); break;
            case Key.F when ctrl: CommandRequested?.Invoke(this, "find"); break;
            case Key.H when ctrl: CommandRequested?.Invoke(this, "replace"); break;
            case Key.P when ctrl: CommandRequested?.Invoke(this, "print"); break;
            case Key.OemPlus when ctrl && shift: CommandRequested?.Invoke(this, "insertrow"); break;
            case Key.OemMinus when ctrl: CommandRequested?.Invoke(this, "deleterow"); break;
            case Key.Space when ctrl: Select(new RangeRef(0, Selection.Col1, CellRef.MaxRows - 1, Selection.Col2), Active); break;
            case Key.Space when shift: Select(new RangeRef(Selection.Row1, 0, Selection.Row2, CellRef.MaxCols - 1), Active); break;
            case Key.OemSemicolon when ctrl: BeginEditRequested?.Invoke(this, DateTime.Now.ToString("dd/MM/yyyy")); break;
            default: return;
        }
        e.Handled = true;
    }

    protected override void OnTextInput(TextCompositionEventArgs e)
    {
        if (string.IsNullOrEmpty(e.Text) || char.IsControl(e.Text[0])) return;
        BeginEditRequested?.Invoke(this, e.Text);
        e.Handled = true;
    }

    private void Move(int dRow, int dCol, bool extend, bool jump)
    {
        if (Sheet is null) return;
        var from = extend ? (dRow != 0 ? new CellRef(Selection.Row1 == _anchor.Row ? Selection.Row2 : Selection.Row1, _anchor.Col)
                                       : new CellRef(_anchor.Row, Selection.Col1 == _anchor.Col ? Selection.Col2 : Selection.Col1))
                          : Active;
        if (!extend) _anchor = Active;
        var target = jump ? JumpTarget(from, dRow, dCol) : Step(from, dRow, dCol);
        if (extend)
        {
            var corner = dRow != 0 ? new CellRef(target.Row, from.Col) : new CellRef(from.Row, target.Col);
            var other = dRow != 0 ? new CellRef(Selection.Row1 == from.Row ? Selection.Row2 : Selection.Row1, Selection.Col1)
                                  : new CellRef(Selection.Row1, Selection.Col1 == from.Col ? Selection.Col2 : Selection.Col1);
            var range = dRow != 0 ? new RangeRef(target.Row, Selection.Col1, other.Row, Selection.Col2)
                                  : new RangeRef(Selection.Row1, target.Col, Selection.Row2, other.Col);
            Select(range, Active);
            EnsureVisible(corner);
        }
        else
        {
            _anchor = target;
            Select(RangeRef.Single(target), target);
        }
    }

    private CellRef Step(CellRef from, int dRow, int dCol)
    {
        var r = from.Row;
        var c = from.Col;
        if (Sheet?.MergeAt(from) is { } m)
        {
            if (dRow > 0) r = m.Row2;
            if (dCol > 0) c = m.Col2;
        }
        r = Math.Clamp(r + dRow, 0, CellRef.MaxRows - 1);
        c = Math.Clamp(c + dCol, 0, CellRef.MaxCols - 1);
        // Saltar filas ocultas por el filtro.
        while (Sheet is not null && Sheet.HiddenRows.Contains(r) && r > 0 && r < CellRef.MaxRows - 1) r += Math.Sign(dRow == 0 ? 1 : dRow);
        return new CellRef(r, c);
    }

    /// <summary>Ctrl+flecha: salta al borde del bloque de datos.</summary>
    private CellRef JumpTarget(CellRef from, int dRow, int dCol)
    {
        if (Sheet is null) return from;
        dRow = Math.Sign(dRow);
        dCol = Math.Sign(dCol);
        bool Has(CellRef c) => c.IsValid && Sheet.Get(c)?.Value is not null;
        var current = from;
        var next = current.Offset(dRow, dCol);
        if (!next.IsValid) return current;
        if (Has(current) && Has(next))
        {
            while (Has(next.Offset(dRow, dCol))) next = next.Offset(dRow, dCol);
            return next;
        }
        var used = Sheet.UsedRange;
        var limit = used is null ? 0 : dRow != 0 ? (dRow > 0 ? used.Value.Row2 : 0) : (dCol > 0 ? used.Value.Col2 : 0);
        while (next.IsValid && !Has(next))
        {
            if ((dRow > 0 && next.Row >= limit) || (dCol > 0 && next.Col >= limit))
                return dRow != 0 ? new CellRef(dRow > 0 ? CellRef.MaxRows - 1 : 0, from.Col) : new CellRef(from.Row, dCol > 0 ? CellRef.MaxCols - 1 : 0);
            next = next.Offset(dRow, dCol);
        }
        return next.IsValid ? next : current;
    }

    /// <summary>Entrar/Tab: se mueve dentro de la selección si es un rango; si no, como una flecha.</summary>
    public void MoveWithin(int dRow, int dCol)
    {
        if (Selection.IsSingleCell || Selection.Count > 100000)
        {
            var target = Step(Active, dRow, dCol);
            _anchor = target;
            Select(RangeRef.Single(target), target);
            return;
        }
        var r = Active.Row;
        var c = Active.Col;
        if (dCol != 0)
        {
            c += dCol;
            if (c > Selection.Col2) { c = Selection.Col1; r++; }
            if (c < Selection.Col1) { c = Selection.Col2; r--; }
        }
        else
        {
            r += dRow;
            if (r > Selection.Row2) { r = Selection.Row1; c++; }
            if (r < Selection.Row1) { r = Selection.Row2; c--; }
        }
        if (r > Selection.Row2) r = Selection.Row1;
        if (r < Selection.Row1) r = Selection.Row2;
        if (c > Selection.Col2) c = Selection.Col1;
        if (c < Selection.Col1) c = Selection.Col2;
        Active = new CellRef(r, c);
        EnsureVisible(Active);
        InvalidateVisual();
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    protected override void OnRenderSizeChanged(SizeChangedInfo sizeInfo)
    {
        base.OnRenderSizeChanged(sizeInfo);
        ViewChanged?.Invoke(this, EventArgs.Empty);
    }
}
