using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Effects;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;
using NovaOffice.Pdf.Engine.Editing;
using NovaOffice.Pdf.Engine.Pdfium;
using NovaOffice.Proofing;
using Path = System.Windows.Shapes.Path;

namespace NovaOffice.Pdf.Views;

public enum PdfTool
{
    Select, Hand,
    Highlight, Underline, StrikeOut, Note, Ink, Rectangle, Ellipse, Line, Arrow, Stamp, TextBox, Signature,
    EditObjects, AddText, AddImage, Redact,
    FieldText, FieldCheckBox, FieldCombo, FieldList, FieldButton,
}

/// <summary>Lo que el visor necesita de su dueño (el ViewModel) para aplicar las acciones del usuario.</summary>
public interface IPdfViewerHost
{
    void OnMarkup(int page, IReadOnlyList<Rect> lines, PdfTool tool, string text);
    void OnPointTool(int page, Point at, PdfTool tool);
    void OnRectTool(int page, Rect rect, PdfTool tool);
    void OnInk(int page, IReadOnlyList<Point> stroke);
    void OnLine(int page, Point from, Point to, PdfTool tool);
    void OnMoveAnnotation(int page, int index, Rect rect);
    void OnDeleteAnnotation(int page, int index);
    void OnMoveObject(int page, int index, Vector delta);
    void OnResizeImage(int page, int index, Rect rect);
    void OnDeleteObject(int page, int index);
    void OnEditText(int page, PdfPageObject obj, string text);
    void OnAddText(int page, Point baseline, string text);
    void OnFormValue(int page, int annotIndex, string value);
    void OnLink(PdfLink link);
    void OnViewerPageChanged(int page);
}

/// <summary>
/// Visor de páginas con desplazamiento continuo: dibuja sólo las páginas visibles (en segundo
/// plano con PDFium) y encima una capa con la selección de texto, las anotaciones seleccionadas,
/// los resultados de búsqueda, las zonas a ocultar y los campos de formulario editables.
/// </summary>
public sealed class PdfViewer : Grid
{
    private const double Gap = 16;
    private readonly ScrollViewer _scroll;
    private readonly Canvas _surface = new() { Background = Brushes.Transparent };
    private readonly Canvas _overlay = new() { IsHitTestVisible = true };
    private readonly List<Border> _pageFrames = new();
    private readonly List<Image> _pageImages = new();
    private readonly Dictionary<int, (double Scale, BitmapSource Image)> _cache = new();
    private readonly HashSet<int> _pending = new();
    private readonly Dictionary<int, IReadOnlyList<PdfChar>> _chars = new();
    private readonly Dictionary<int, IReadOnlyList<PdfAnnotationInfo>> _annots = new();
    private readonly Dictionary<int, IReadOnlyList<PdfPageObject>> _objects = new();
    private PdfiumDocument? _doc;
    private List<Size> _sizes = new();
    private List<double> _tops = new();
    private double _zoom = 1;
    private int _version;
    private int _currentPage;

    // Interacción
    private Point _downSurface;
    private bool _dragging;
    private int _dragPage = -1;
    private int _anchorChar = -1;
    private int _focusChar = -1;
    private int _selectionPage = -1;
    private Point _scrollStart;
    private readonly List<Point> _ink = new();
    private (int Page, int Index)? _selectedAnnot;
    private (int Page, int Index)? _selectedObject;
    private bool _resizing;
    private Rect _preview = Rect.Empty;
    private Point _lineStart;
    private Point _lineEnd;
    private TextBox? _editor;
    private Action<string>? _editorCommit;

    public PdfViewer()
    {
        Background = (Brush)new BrushConverter().ConvertFromString("#E6E7EA")!;
        SetResourceReference(BackgroundProperty, "Brush.SurfaceAlt");
        _scroll = new ScrollViewer
        {
            HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            Content = _surface,
            Focusable = false,
            PanningMode = PanningMode.Both,
        };
        Panel.SetZIndex(_overlay, 1000);
        _surface.Children.Add(_overlay);
        Children.Add(_scroll);
        Focusable = true;
        FocusVisualStyle = null;
        _scroll.ScrollChanged += (_, _) =>
        {
            UpdateVisiblePages();
            UpdateCurrentPage();
            RefreshOverlayIfRangeChanged();
        };
        SizeChanged += (_, e) =>
        {
            if (e.PreviousSize.Width <= 0 && _doc is not null) FitWidth();
            else Layout();
        };
        _surface.MouseLeftButtonDown += OnDown;
        _surface.MouseMove += OnMove;
        _surface.MouseLeftButtonUp += OnUp;
        _surface.MouseRightButtonUp += (_, _) => { if (Tool != PdfTool.Select) Tool = PdfTool.Select; };
        PreviewMouseWheel += OnWheel;
        KeyDown += OnKey;
    }

    public IPdfViewerHost? Host { get; set; }
    public AutoCorrectEngine? AutoCorrect { get; set; }

    private PdfTool _tool;
    public PdfTool Tool
    {
        get => _tool;
        set
        {
            _tool = value;
            CancelEdit();
            _selectedAnnot = null;
            _selectedObject = null;
            Cursor = value switch
            {
                PdfTool.Hand => Cursors.Hand,
                PdfTool.Select or PdfTool.Highlight or PdfTool.Underline or PdfTool.StrikeOut => Cursors.IBeam,
                PdfTool.EditObjects => Cursors.Arrow,
                _ => Cursors.Cross,
            };
            RefreshOverlay();
            ToolChanged?.Invoke(this, EventArgs.Empty);
        }
    }

    public event EventHandler? ToolChanged;
    public event EventHandler? ZoomChanged;
    public event EventHandler? SelectionChanged;

    public double Zoom => _zoom;
    public int CurrentPage => _currentPage;
    public int PageCount => _sizes.Count;
    private double Scale => _zoom * 96 / 72;

    /// <summary>Muestra los campos de formulario como controles editables.</summary>
    public bool FillForms { get; set; } = true;
    public IReadOnlyList<PdfFormField> Fields { get; set; } = Array.Empty<PdfFormField>();
    public IReadOnlyList<(int Page, Rect Rect)> PendingRedactions { get; set; } = Array.Empty<(int, Rect)>();
    public IReadOnlyList<PdfSearchHit> SearchHits { get; set; } = Array.Empty<PdfSearchHit>();
    public int CurrentHit { get; set; } = -1;
    public Color InkColor { get; set; } = Colors.Blue;
    public double InkWidth { get; set; } = 2;

    // ───────────────────────────── Documento ─────────────────────────────

    /// <summary>Carga (o recarga tras un cambio) el documento conservando la posición.</summary>
    public void SetDocument(PdfiumDocument doc)
    {
        var first = _doc is null;
        var offset = _scroll.VerticalOffset;
        _doc = doc;
        _version++;
        _cache.Clear();
        _pending.Clear();
        _chars.Clear();
        _annots.Clear();
        _objects.Clear();
        _selectedAnnot = null;
        _selectedObject = null;
        ClearTextSelection();
        _sizes = doc.GetPageSizes().ToList();
        foreach (var f in _pageFrames) _surface.Children.Remove(f);
        _pageFrames.Clear();
        _pageImages.Clear();
        for (var i = 0; i < _sizes.Count; i++)
        {
            var image = new Image { Stretch = Stretch.Fill };
            RenderOptions.SetBitmapScalingMode(image, BitmapScalingMode.HighQuality);
            var frame = new Border
            {
                Background = Brushes.White,
                Child = image,
                Effect = new DropShadowEffect { BlurRadius = 8, ShadowDepth = 1, Opacity = 0.25, Direction = 270 },
            };
            _pageFrames.Add(frame);
            _pageImages.Add(image);
            _surface.Children.Add(frame);
        }
        if (first && ActualWidth > 0) FitWidth();
        else
        {
            Layout();
            _scroll.ScrollToVerticalOffset(Math.Min(offset, Math.Max(0, _surface.Height - _scroll.ViewportHeight)));
        }
        _currentPage = Math.Clamp(_currentPage, 0, Math.Max(0, _sizes.Count - 1));
        UpdateVisiblePages();
        RefreshOverlay();
    }

    private void Layout()
    {
        if (_doc is null) return;
        var scale = Scale;
        var maxWidth = _sizes.Count == 0 ? 0 : _sizes.Max(s => s.Width) * scale;
        // Se descuenta la barra vertical aunque todavía no se vea: si no, al aparecer obligaría a sacar la horizontal.
        var needsBar = Gap + _sizes.Sum(s => s.Height * scale + Gap) > ActualHeight;
        var visible = Math.Max(0, ActualWidth - (needsBar ? SystemParameters.VerticalScrollBarWidth : 0));
        var width = Math.Max(maxWidth + 2 * Gap, visible);
        _tops = new List<double>();
        var y = Gap;
        for (var i = 0; i < _sizes.Count; i++)
        {
            _tops.Add(y);
            var w = _sizes[i].Width * scale;
            var h = _sizes[i].Height * scale;
            var frame = _pageFrames[i];
            frame.Width = w;
            frame.Height = h;
            Canvas.SetLeft(frame, (width - w) / 2);
            Canvas.SetTop(frame, y);
            y += h + Gap;
        }
        _surface.Width = width;
        _surface.Height = y;
        _overlay.Width = width;
        _overlay.Height = y;
        UpdateVisiblePages();
        RefreshOverlay();
    }

    private Rect PageRect(int page)
    {
        var scale = Scale;
        var w = _sizes[page].Width * scale;
        return new Rect((_surface.Width - w) / 2, _tops[page], w, _sizes[page].Height * scale);
    }

    /// <summary>Punto de la superficie → (página, punto en puntos de la página). −1 si no cae en ninguna.</summary>
    private (int Page, Point At) Hit(Point surface, bool nearest = false)
    {
        for (var i = 0; i < _sizes.Count; i++)
        {
            var r = PageRect(i);
            var expanded = nearest ? new Rect(r.X - Gap, r.Y - Gap / 2, r.Width + 2 * Gap, r.Height + Gap) : r;
            if (expanded.Contains(surface))
                return (i, new Point(Math.Clamp((surface.X - r.X) / Scale, 0, _sizes[i].Width), Math.Clamp((surface.Y - r.Y) / Scale, 0, _sizes[i].Height)));
        }
        return (-1, default);
    }

    private Point ToSurface(int page, Point at)
    {
        var r = PageRect(page);
        return new Point(r.X + at.X * Scale, r.Y + at.Y * Scale);
    }

    private Rect ToSurface(int page, Rect rect) => new(ToSurface(page, rect.TopLeft), ToSurface(page, rect.BottomRight));

    // ───────────────────────────── Zoom y navegación ─────────────────────────────

    public void SetZoom(double zoom, Point? anchor = null)
    {
        zoom = Math.Clamp(zoom, 0.1, 6);
        if (Math.Abs(zoom - _zoom) < 0.001 || _doc is null) return;
        var viewport = anchor ?? new Point(_scroll.ViewportWidth / 2, _scroll.ViewportHeight / 2);
        var (page, at) = Hit(new Point(_scroll.HorizontalOffset + viewport.X, _scroll.VerticalOffset + viewport.Y), nearest: true);
        _zoom = zoom;
        _cache.Clear();
        Layout();
        if (page >= 0)
        {
            var target = ToSurface(page, at);
            _scroll.ScrollToHorizontalOffset(target.X - viewport.X);
            _scroll.ScrollToVerticalOffset(target.Y - viewport.Y);
        }
        ZoomChanged?.Invoke(this, EventArgs.Empty);
    }

    public void FitWidth()
    {
        if (_doc is null || _sizes.Count == 0) return;
        var available = Math.Max(100, (ActualWidth > 0 ? ActualWidth : 800) - 2 * Gap - SystemParameters.VerticalScrollBarWidth);
        var page = _sizes[Math.Clamp(_currentPage, 0, _sizes.Count - 1)];
        // Se conserva lo que se ve arriba; recién abierto, eso es el principio del documento.
        if (_tops.Count != _sizes.Count) Layout();
        SetZoom(available / (page.Width * 96 / 72), new Point(_scroll.ViewportWidth / 2, 0));
        Layout();
    }

    public void FitPage()
    {
        if (_doc is null || _sizes.Count == 0) return;
        var page = _sizes[Math.Clamp(_currentPage, 0, _sizes.Count - 1)];
        var w = Math.Max(100, ActualWidth - 2 * Gap - SystemParameters.VerticalScrollBarWidth);
        var h = Math.Max(100, ActualHeight - 2 * Gap);
        var current = _currentPage;
        if (_tops.Count != _sizes.Count) Layout();
        SetZoom(Math.Min(w / (page.Width * 96 / 72), h / (page.Height * 96 / 72)));
        GoToPage(current);
    }

    public void GoToPage(int page, double? topPt = null)
    {
        if (_doc is null || _sizes.Count == 0) return;
        page = Math.Clamp(page, 0, _sizes.Count - 1);
        var y = _tops[page] - Gap / 2 + (topPt ?? 0) * Scale;
        _scroll.ScrollToVerticalOffset(y);
        _currentPage = page;
        Host?.OnViewerPageChanged(page);
    }

    public void ShowRect(int page, Rect rect)
    {
        if (_doc is null || page < 0 || page >= _sizes.Count) return;
        var r = ToSurface(page, rect);
        if (r.Top < _scroll.VerticalOffset || r.Bottom > _scroll.VerticalOffset + _scroll.ViewportHeight)
            _scroll.ScrollToVerticalOffset(r.Top - _scroll.ViewportHeight / 3);
        if (r.Left < _scroll.HorizontalOffset || r.Right > _scroll.HorizontalOffset + _scroll.ViewportWidth)
            _scroll.ScrollToHorizontalOffset(r.Left - 40);
    }

    private void UpdateCurrentPage()
    {
        if (_sizes.Count == 0) return;
        var middle = _scroll.VerticalOffset + _scroll.ViewportHeight / 3;
        var page = 0;
        for (var i = 0; i < _tops.Count; i++)
            if (_tops[i] <= middle) page = i;
        if (page == _currentPage) return;
        _currentPage = page;
        Host?.OnViewerPageChanged(page);
    }

    private void OnWheel(object sender, MouseWheelEventArgs e)
    {
        if (!Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
        SetZoom(_zoom * (e.Delta > 0 ? 1.1 : 1 / 1.1), e.GetPosition(_scroll));
        e.Handled = true;
    }

    // ───────────────────────────── Dibujo de páginas ─────────────────────────────

    private void UpdateVisiblePages()
    {
        if (_doc is null || _tops.Count != _sizes.Count) return;
        var top = _scroll.VerticalOffset - 400;
        var bottom = _scroll.VerticalOffset + Math.Max(_scroll.ViewportHeight, ActualHeight) + 400;
        var dpi = PresentationSource.FromVisual(this)?.CompositionTarget?.TransformToDevice.M11 ?? 1;
        var pixelScale = Math.Min(Scale * dpi, 4000 / Math.Max(1, _sizes.Max(s => Math.Max(s.Width, s.Height))));
        for (var i = 0; i < _sizes.Count; i++)
        {
            var pageTop = _tops[i];
            var pageBottom = pageTop + _sizes[i].Height * Scale;
            var visible = pageBottom >= top && pageTop <= bottom;
            if (!visible)
            {
                // Libera memoria de las páginas lejanas.
                if (_pageImages[i].Source is not null && (pageBottom < top - 3000 || pageTop > bottom + 3000))
                {
                    _pageImages[i].Source = null;
                    _cache.Remove(i);
                }
                continue;
            }
            if (_cache.TryGetValue(i, out var cached))
            {
                _pageImages[i].Source = cached.Image;
                if (Math.Abs(cached.Scale - pixelScale) < 0.01) continue;
            }
            if (!_pending.Add(i)) continue;
            var page = i;
            var version = _version;
            var doc = _doc;
            var scale = pixelScale;
            Task.Run(() =>
            {
                try { return doc.Render(page, scale); }
                catch (Exception ex) when (ex is InvalidDataException or ObjectDisposedException or OutOfMemoryException) { return null; }
            }).ContinueWith(t =>
            {
                _pending.Remove(page);
                if (version != _version || t.Result is null) return;
                _cache[page] = (scale, t.Result);
                if (page < _pageImages.Count) _pageImages[page].Source = t.Result;
                // Si el zoom cambió mientras se dibujaba, se repite a la escala actual (si no, queda borrosa).
                UpdateVisiblePages();
            }, (SynchronizationContext.Current is null ? TaskScheduler.Current : TaskScheduler.FromCurrentSynchronizationContext()));
        }
    }

    // ───────────────────────────── Datos por página (perezosos) ─────────────────────────────

    private IReadOnlyList<PdfChar> Chars(int page)
    {
        if (!_chars.TryGetValue(page, out var chars)) _chars[page] = chars = _doc!.GetChars(page);
        return chars;
    }

    public IReadOnlyList<PdfAnnotationInfo> Annotations(int page)
    {
        if (!_annots.TryGetValue(page, out var list)) _annots[page] = list = PdfiumEditing.ListAnnotations(_doc!, page);
        return list;
    }

    private IReadOnlyList<PdfPageObject> Objects(int page)
    {
        if (!_objects.TryGetValue(page, out var list)) _objects[page] = list = PdfiumEditing.ListObjects(_doc!, page);
        return list;
    }

    private static readonly HashSet<string> Movable = new() { "Text", "Stamp", "Square", "Circle", "Ink", "FreeText", "Line", "Polygon", "PolyLine", "FileAttachment" };
    private static readonly HashSet<string> Hidden = new() { "Link", "Widget", "Popup" };

    // ───────────────────────────── Selección de texto ─────────────────────────────

    public string SelectedText { get; private set; } = "";
    public int SelectionPage => _selectionPage;
    public IReadOnlyList<Rect> SelectionRects { get; private set; } = Array.Empty<Rect>();

    public void ClearTextSelection()
    {
        _anchorChar = _focusChar = -1;
        _selectionPage = -1;
        SelectedText = "";
        SelectionRects = Array.Empty<Rect>();
    }

    private int CharAt(int page, Point at, bool nearest)
    {
        var chars = Chars(page);
        var best = -1;
        var bestDistance = double.MaxValue;
        for (var i = 0; i < chars.Count; i++)
        {
            var box = chars[i].Box;
            if (box.IsEmpty || box.Width <= 0) continue;
            if (box.Contains(at)) return i;
            if (!nearest) continue;
            var dx = at.X < box.Left ? box.Left - at.X : at.X > box.Right ? at.X - box.Right : 0;
            var dy = at.Y < box.Top ? box.Top - at.Y : at.Y > box.Bottom ? at.Y - box.Bottom : 0;
            var d = dx + dy * 4;
            if (d < bestDistance)
            {
                bestDistance = d;
                best = i;
            }
        }
        return nearest && bestDistance < 60 ? best : -1;
    }

    private void UpdateTextSelection()
    {
        if (_selectionPage < 0 || _anchorChar < 0 || _focusChar < 0)
        {
            SelectedText = "";
            SelectionRects = Array.Empty<Rect>();
            return;
        }
        var chars = Chars(_selectionPage);
        var a = Math.Min(_anchorChar, _focusChar);
        var b = Math.Max(_anchorChar, _focusChar);
        var sb = new StringBuilder();
        var rects = new List<Rect>();
        Rect? line = null;
        for (var i = a; i <= b && i < chars.Count; i++)
        {
            var c = chars[i];
            sb.Append(c.Value);
            if (c.Box.IsEmpty || c.Box.Width <= 0 || c.Box.Height <= 0) continue;
            if (line is { } l && Math.Abs(l.Top - c.Box.Top) < l.Height * 0.5 && c.Box.Left >= l.Left - 1) line = Rect.Union(l, c.Box);
            else
            {
                if (line is { } done) rects.Add(done);
                line = c.Box;
            }
        }
        if (line is { } last) rects.Add(last);
        SelectedText = sb.ToString().Replace("\r\n", "\n").Replace("\n", Environment.NewLine);
        SelectionRects = rects;
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    public void SelectAllOnPage()
    {
        if (_doc is null || _sizes.Count == 0) return;
        var chars = Chars(_currentPage);
        if (chars.Count == 0) return;
        _selectionPage = _currentPage;
        _anchorChar = 0;
        _focusChar = chars.Count - 1;
        UpdateTextSelection();
        RefreshOverlay();
    }

    // ───────────────────────────── Ratón ─────────────────────────────

    private static bool IsMarkup(PdfTool t) => t is PdfTool.Highlight or PdfTool.Underline or PdfTool.StrikeOut;
    private static bool IsRectTool(PdfTool t) => t is PdfTool.Rectangle or PdfTool.Ellipse or PdfTool.TextBox or PdfTool.AddImage or PdfTool.Redact
        or PdfTool.FieldText or PdfTool.FieldCheckBox or PdfTool.FieldCombo or PdfTool.FieldList or PdfTool.FieldButton;

    private void OnDown(object sender, MouseButtonEventArgs e)
    {
        if (_doc is null) return;
        if (_editor is not null && !_editor.IsMouseOver) CommitEdit();
        Focus();
        _downSurface = e.GetPosition(_surface);
        var (page, at) = Hit(_downSurface);
        _dragPage = page;
        _dragging = true;
        _preview = Rect.Empty;
        _surface.CaptureMouse();
        e.Handled = true;

        switch (Tool)
        {
            case PdfTool.Hand:
                _scrollStart = new Point(_scroll.HorizontalOffset, _scroll.VerticalOffset);
                _downSurface = e.GetPosition(this);
                return;
            case PdfTool.Select:
            {
                if (page < 0) { ClearTextSelection(); RefreshOverlay(); return; }
                // ¿Clic en el asa o dentro de una anotación seleccionable?
                var annot = Annotations(page).Where(x => !Hidden.Contains(x.Subtype) && Inflate(x.Bounds, 2).Contains(at)).OrderBy(x => x.Bounds.Width * x.Bounds.Height).FirstOrDefault();
                if (annot is not null)
                {
                    _selectedAnnot = (page, annot.Index);
                    ClearTextSelection();
                    RefreshOverlay();
                    SelectionChanged?.Invoke(this, EventArgs.Empty);
                    return;
                }
                _selectedAnnot = null;
                if (e.ClickCount == 2)
                {
                    SelectWord(page, at);
                    return;
                }
                _selectionPage = page;
                _anchorChar = _focusChar = CharAt(page, at, nearest: false);
                UpdateTextSelection();
                RefreshOverlay();
                return;
            }
            case PdfTool.Highlight or PdfTool.Underline or PdfTool.StrikeOut:
                if (page < 0) return;
                _selectionPage = page;
                _anchorChar = _focusChar = CharAt(page, at, nearest: true);
                UpdateTextSelection();
                RefreshOverlay();
                return;
            case PdfTool.EditObjects:
            {
                if (page < 0) { _selectedObject = null; RefreshOverlay(); return; }
                if (_selectedObject is { } sel && sel.Page == page && Objects(page).FirstOrDefault(o => o.Index == sel.Index) is { Kind: PdfObjectKind.Image } img
                    && (at - img.Bounds.BottomRight).Length * Scale < 10)
                {
                    _resizing = true;
                    return;
                }
                _resizing = false;
                var hit = Objects(page).Where(o => Inflate(o.Bounds, 1.5).Contains(at))
                    .OrderBy(o => o.Kind == PdfObjectKind.Text ? 0 : 1).ThenBy(o => o.Bounds.Width * o.Bounds.Height).FirstOrDefault();
                _selectedObject = hit is null ? null : (page, hit.Index);
                if (hit is { Kind: PdfObjectKind.Text } && e.ClickCount == 2)
                {
                    _dragging = false;
                    _surface.ReleaseMouseCapture();
                    BeginTextEdit(page, hit);
                    return;
                }
                RefreshOverlay();
                SelectionChanged?.Invoke(this, EventArgs.Empty);
                return;
            }
            case PdfTool.Ink:
                _ink.Clear();
                if (page >= 0) _ink.Add(at);
                return;
        }
    }

    private static Rect Inflate(Rect r, double by)
    {
        if (r.IsEmpty) return r;
        r.Inflate(by, by);
        return r;
    }

    private void SelectWord(int page, Point at)
    {
        var chars = Chars(page);
        var i = CharAt(page, at, nearest: false);
        if (i < 0) return;
        var a = i;
        var b = i;
        while (a > 0 && char.IsLetterOrDigit(chars[a - 1].Value)) a--;
        while (b < chars.Count - 1 && char.IsLetterOrDigit(chars[b + 1].Value)) b++;
        _selectionPage = page;
        _anchorChar = a;
        _focusChar = b;
        UpdateTextSelection();
        RefreshOverlay();
    }

    private void OnMove(object sender, MouseEventArgs e)
    {
        if (_doc is null) return;
        var position = e.GetPosition(_surface);
        if (!_dragging)
        {
            if (Tool == PdfTool.Select)
            {
                var (p, at) = Hit(position);
                var overLink = p >= 0 && _doc.GetLinkAt(p, at) is not null;
                Cursor = overLink ? Cursors.Hand : Cursors.IBeam;
            }
            return;
        }
        var (page, point) = _dragPage >= 0 ? (_dragPage, ClampToPage(_dragPage, position)) : Hit(position);
        switch (Tool)
        {
            case PdfTool.Hand:
            {
                var now = e.GetPosition(this);
                _scroll.ScrollToHorizontalOffset(_scrollStart.X - (now.X - _downSurface.X));
                _scroll.ScrollToVerticalOffset(_scrollStart.Y - (now.Y - _downSurface.Y));
                return;
            }
            case PdfTool.Select when _selectedAnnot is { } sa:
            {
                if (page < 0 || !Movable.Contains(Annotations(sa.Page).First(a => a.Index == sa.Index).Subtype)) return;
                var b = Annotations(sa.Page).First(a => a.Index == sa.Index).Bounds;
                var delta = (position - _downSurface) / Scale;
                _preview = new Rect(b.X + delta.X, b.Y + delta.Y, b.Width, b.Height);
                RefreshOverlay();
                return;
            }
            case PdfTool.Select or PdfTool.Highlight or PdfTool.Underline or PdfTool.StrikeOut:
            {
                if (_selectionPage < 0 || page != _selectionPage) return;
                var index = CharAt(page, point, nearest: true);
                if (index < 0) return;
                if (_anchorChar < 0) _anchorChar = index;
                _focusChar = index;
                UpdateTextSelection();
                RefreshOverlay();
                return;
            }
            case PdfTool.EditObjects when _selectedObject is { } so:
            {
                var obj = Objects(so.Page).FirstOrDefault(o => o.Index == so.Index);
                if (obj is null) return;
                var delta = (position - _downSurface) / Scale;
                _preview = _resizing
                    ? new Rect(obj.Bounds.X, obj.Bounds.Y, Math.Max(4, obj.Bounds.Width + delta.X), Math.Max(4, obj.Bounds.Height + delta.Y))
                    : new Rect(obj.Bounds.X + delta.X, obj.Bounds.Y + delta.Y, obj.Bounds.Width, obj.Bounds.Height);
                RefreshOverlay();
                return;
            }
            case PdfTool.Ink:
                if (_dragPage < 0) return;
                _ink.Add(point);
                RefreshOverlay();
                return;
            default:
                if (_dragPage < 0) return;
                _lineStart = ClampToPage(_dragPage, _downSurface);
                _lineEnd = point;
                _preview = new Rect(_lineStart, point);
                RefreshOverlay();
                return;
        }
    }

    private Point ClampToPage(int page, Point surface)
    {
        var r = PageRect(page);
        return new Point(Math.Clamp((surface.X - r.X) / Scale, 0, _sizes[page].Width), Math.Clamp((surface.Y - r.Y) / Scale, 0, _sizes[page].Height));
    }

    private void OnUp(object sender, MouseButtonEventArgs e)
    {
        if (!_dragging || _doc is null) return;
        _dragging = false;
        _surface.ReleaseMouseCapture();
        var position = e.GetPosition(_surface);
        var moved = (position - _downSurface).Length > 3;
        var page = _dragPage;
        var preview = _preview;
        _preview = Rect.Empty;
        if (page < 0 && Tool != PdfTool.Hand) { RefreshOverlay(); return; }
        var at = page >= 0 ? ClampToPage(page, position) : default;
        var start = page >= 0 ? ClampToPage(page, _downSurface) : default;

        switch (Tool)
        {
            case PdfTool.Hand:
                return;
            case PdfTool.Select:
                if (_selectedAnnot is { } sa)
                {
                    if (moved && !preview.IsEmpty) Host?.OnMoveAnnotation(sa.Page, sa.Index, preview);
                    RefreshOverlay();
                    return;
                }
                if (!moved && _doc.GetLinkAt(page, at) is { } link)
                {
                    ClearTextSelection();
                    RefreshOverlay();
                    Host?.OnLink(link);
                }
                return;
            case PdfTool.Highlight or PdfTool.Underline or PdfTool.StrikeOut:
                if (SelectionRects.Count > 0 && SelectedText.Trim().Length > 0) Host?.OnMarkup(_selectionPage, SelectionRects, Tool, SelectedText);
                ClearTextSelection();
                RefreshOverlay();
                return;
            case PdfTool.EditObjects:
                if (_selectedObject is { } so && moved && !preview.IsEmpty)
                {
                    var obj = Objects(so.Page).FirstOrDefault(o => o.Index == so.Index);
                    if (obj is not null)
                    {
                        if (_resizing) Host?.OnResizeImage(so.Page, so.Index, preview);
                        else Host?.OnMoveObject(so.Page, so.Index, preview.TopLeft - obj.Bounds.TopLeft);
                    }
                }
                _resizing = false;
                RefreshOverlay();
                return;
            case PdfTool.Ink:
                if (_ink.Count >= 2) Host?.OnInk(page, _ink.ToList());
                _ink.Clear();
                RefreshOverlay();
                return;
            case PdfTool.Line or PdfTool.Arrow:
                if (moved) Host?.OnLine(page, start, at, Tool);
                RefreshOverlay();
                return;
            case PdfTool.Note or PdfTool.Stamp or PdfTool.Signature:
                Host?.OnPointTool(page, at, Tool);
                return;
            case PdfTool.AddText:
                BeginNewText(page, at);
                return;
            default:
                if (IsRectTool(Tool))
                {
                    var rect = new Rect(start, at);
                    if (rect.Width < 4 || rect.Height < 4)
                    {
                        // Un clic sin arrastrar: tamaño predeterminado según la herramienta.
                        var size = Tool switch
                        {
                            PdfTool.FieldCheckBox => new Size(14, 14),
                            PdfTool.FieldText or PdfTool.FieldCombo => new Size(160, 20),
                            PdfTool.FieldList => new Size(140, 60),
                            PdfTool.FieldButton => new Size(90, 24),
                            PdfTool.TextBox => new Size(180, 40),
                            PdfTool.AddImage => new Size(160, 120),
                            _ => Size.Empty,
                        };
                        if (size.IsEmpty) { RefreshOverlay(); return; }
                        rect = new Rect(at, size);
                    }
                    Host?.OnRectTool(page, rect, Tool);
                }
                RefreshOverlay();
                return;
        }
    }

    private void OnKey(object sender, KeyEventArgs e)
    {
        if (_editor is not null) return;
        var ctrl = Keyboard.Modifiers.HasFlag(ModifierKeys.Control);
        switch (e.Key)
        {
            case Key.Delete or Key.Back when _selectedAnnot is { } a:
                _selectedAnnot = null;
                Host?.OnDeleteAnnotation(a.Page, a.Index);
                e.Handled = true;
                break;
            case Key.Delete or Key.Back when _selectedObject is { } o:
                _selectedObject = null;
                Host?.OnDeleteObject(o.Page, o.Index);
                e.Handled = true;
                break;
            case Key.C when ctrl && SelectedText.Length > 0:
                Clipboard.SetText(SelectedText);
                e.Handled = true;
                break;
            case Key.A when ctrl:
                SelectAllOnPage();
                e.Handled = true;
                break;
            case Key.Escape:
                ClearTextSelection();
                _selectedAnnot = null;
                _selectedObject = null;
                if (Tool != PdfTool.Select) Tool = PdfTool.Select;
                RefreshOverlay();
                e.Handled = true;
                break;
            case Key.PageDown or Key.Next:
                GoToPage(_currentPage + 1);
                e.Handled = true;
                break;
            case Key.PageUp or Key.Prior:
                GoToPage(_currentPage - 1);
                e.Handled = true;
                break;
            case Key.Home when ctrl:
                GoToPage(0);
                e.Handled = true;
                break;
            case Key.End when ctrl:
                GoToPage(_sizes.Count - 1);
                e.Handled = true;
                break;
        }
    }

    public (int Page, int Index)? SelectedAnnotation => _selectedAnnot;
    public (int Page, int Index)? SelectedObject => _selectedObject;

    // ───────────────────────────── Edición de texto en línea ─────────────────────────────

    private void BeginTextEdit(int page, PdfPageObject obj)
    {
        var rect = ToSurface(page, Inflate(obj.Bounds, 2));
        OpenEditor(rect, obj.Text, Math.Max(8, obj.FontSize * Scale), text =>
        {
            if (text != obj.Text) Host?.OnEditText(page, obj, text);
        });
        if (_editor is null) return;
        // Se muestra con la misma familia que el PDF si está instalada (Calibri-Bold → Calibri, negrita).
        var name = obj.FontName;
        var family = name.Split('-', ',')[0].Replace("MT", "").Replace("PS", "");
        family = System.Text.RegularExpressions.Regex.Replace(family, "(?<=[a-z])(?=[A-Z])", " ").Trim();
        if (family.Length > 0 && Fonts.SystemFontFamilies.Any(f => f.Source.Equals(family, StringComparison.OrdinalIgnoreCase)))
            _editor.FontFamily = new FontFamily(family);
        if (name.Contains("Bold", StringComparison.OrdinalIgnoreCase)) _editor.FontWeight = FontWeights.Bold;
        if (name.Contains("Italic", StringComparison.OrdinalIgnoreCase) || name.Contains("Oblique", StringComparison.OrdinalIgnoreCase)) _editor.FontStyle = FontStyles.Italic;
        _editor.Foreground = new SolidColorBrush(Color.FromRgb(obj.Color.R, obj.Color.G, obj.Color.B));
    }

    private void BeginNewText(int page, Point at)
    {
        var rect = ToSurface(page, new Rect(at.X, at.Y - 2, 220, 24));
        OpenEditor(rect, "", Math.Max(8, 12 * Scale), text =>
        {
            if (text.Trim().Length > 0) Host?.OnAddText(page, new Point(at.X, at.Y + 12), text);
        });
    }

    private void OpenEditor(Rect surfaceRect, string text, double fontSize, Action<string> commit)
    {
        CancelEdit();
        _editor = new TextBox
        {
            Text = text,
            FontSize = fontSize,
            MinWidth = Math.Max(60, surfaceRect.Width),
            MinHeight = surfaceRect.Height,
            AcceptsReturn = true,
            BorderBrush = new SolidColorBrush(Color.FromRgb(0xB4, 0x12, 0x3A)),
            BorderThickness = new Thickness(1.5),
            Background = new SolidColorBrush(Color.FromArgb(0xF4, 0xFF, 0xFF, 0xFF)),
            Padding = new Thickness(1),
        };
        _editorCommit = commit;
        Canvas.SetLeft(_editor, surfaceRect.X);
        Canvas.SetTop(_editor, surfaceRect.Y);
        _overlay.Children.Add(_editor);
        AutoCorrectHook.Attach(_editor, () => AutoCorrect);
        // PreviewKeyDown: con AcceptsReturn el TextBox consume Entrar antes de KeyDown.
        _editor.PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape) { CancelEdit(); e.Handled = true; }
            else if (e.Key == Key.Enter && !Keyboard.Modifiers.HasFlag(ModifierKeys.Shift)) { CommitEdit(); e.Handled = true; }
        };
        _editor.LostKeyboardFocus += (_, _) => Dispatcher.BeginInvoke(CommitEdit);
        _editor.Loaded += (_, _) =>
        {
            _editor?.Focus();
            _editor?.SelectAll();
        };
    }

    public bool IsEditingText => _editor is not null;

    public void CommitEdit()
    {
        if (_editor is null) return;
        var text = _editor.Text.TrimEnd('\r', '\n');
        var commit = _editorCommit;
        CancelEdit();
        commit?.Invoke(text);
    }

    private void CancelEdit()
    {
        if (_editor is null) return;
        _overlay.Children.Remove(_editor);
        _editor = null;
        _editorCommit = null;
        Focus();
    }

    // ───────────────────────────── Capa superior ─────────────────────────────

    // Páginas cubiertas por la capa superior la última vez que se dibujó (sólo se dibuja lo visible).
    private (int First, int Last) _overlayRange = (-1, -1);

    private (int First, int Last) OverlayRange()
    {
        var top = _scroll.VerticalOffset - 200;
        var bottom = _scroll.VerticalOffset + Math.Max(_scroll.ViewportHeight, ActualHeight) + 200;
        int first = -1, last = -1;
        for (var p = 0; p < _sizes.Count; p++)
        {
            if (_tops[p] + _sizes[p].Height * Scale < top) continue;
            if (_tops[p] > bottom) break;
            if (first < 0) first = p;
            last = p;
        }
        return (first, last);
    }

    /// <summary>
    /// Al desplazarse aparecen páginas nuevas: se redibuja la capa (campos, resaltados de búsqueda...)
    /// sólo cuando cambia el rango de páginas visibles y no se está escribiendo en un campo.
    /// </summary>
    private void RefreshOverlayIfRangeChanged()
    {
        if (_doc is null || _tops.Count != _sizes.Count) return;
        if (OverlayRange() == _overlayRange) return;
        if (_overlay.IsKeyboardFocusWithin) return;
        RefreshOverlay();
    }

    public void RefreshOverlay()
    {
        if (_doc is null || _tops.Count != _sizes.Count) return;
        _overlayRange = OverlayRange();
        var keep = _editor;
        _overlay.Children.Clear();
        var accent = Color.FromRgb(0xB4, 0x12, 0x3A);
        var top = _scroll.VerticalOffset - 200;
        var bottom = _scroll.VerticalOffset + Math.Max(_scroll.ViewportHeight, ActualHeight) + 200;
        bool Visible(int page) => _tops[page] + _sizes[page].Height * Scale >= top && _tops[page] <= bottom;

        void Box(int page, Rect rect, Brush? fill, Brush? stroke, double thickness = 1, DoubleCollection? dash = null)
        {
            var r = ToSurface(page, rect);
            var shape = new Rectangle { Width = Math.Max(1, r.Width), Height = Math.Max(1, r.Height), Fill = fill, Stroke = stroke, StrokeThickness = thickness, StrokeDashArray = dash, IsHitTestVisible = false };
            Canvas.SetLeft(shape, r.X);
            Canvas.SetTop(shape, r.Y);
            _overlay.Children.Add(shape);
        }

        // Resultados de búsqueda
        for (var i = 0; i < SearchHits.Count; i++)
        {
            var hit = SearchHits[i];
            if (!Visible(hit.PageIndex)) continue;
            foreach (var r in hit.Rects)
                Box(hit.PageIndex, r, new SolidColorBrush(i == CurrentHit ? Color.FromArgb(110, 255, 140, 0) : Color.FromArgb(70, 255, 220, 0)), null);
        }

        // Zonas pendientes de ocultar
        foreach (var (page, rect) in PendingRedactions)
            if (page < _sizes.Count && Visible(page))
                Box(page, rect, new SolidColorBrush(Color.FromArgb(60, 0, 0, 0)), Brushes.Red, 1.5, new DoubleCollection { 4, 2 });

        // Selección de texto
        if (_selectionPage >= 0)
            foreach (var r in SelectionRects)
                Box(_selectionPage, r, new SolidColorBrush(Color.FromArgb(90, 0x33, 0x99, 0xFF)), null);

        // Anotación u objeto seleccionado
        if (_selectedAnnot is { } sa && Annotations(sa.Page).FirstOrDefault(a => a.Index == sa.Index) is { } annot)
        {
            Box(sa.Page, Inflate(_preview.IsEmpty ? annot.Bounds : _preview, 2), null, new SolidColorBrush(accent), 1.5, new DoubleCollection { 3, 2 });
        }
        if (_selectedObject is { } so && Objects(so.Page).FirstOrDefault(o => o.Index == so.Index) is { } obj)
        {
            var r = _preview.IsEmpty ? obj.Bounds : _preview;
            Box(so.Page, Inflate(r, 1), null, new SolidColorBrush(accent), 1.5, new DoubleCollection { 3, 2 });
            if (obj.Kind == PdfObjectKind.Image)
            {
                var handle = ToSurface(so.Page, r.BottomRight);
                var h = new Rectangle { Width = 9, Height = 9, Fill = Brushes.White, Stroke = new SolidColorBrush(accent), StrokeThickness = 1.5, IsHitTestVisible = false };
                Canvas.SetLeft(h, handle.X - 4.5);
                Canvas.SetTop(h, handle.Y - 4.5);
                _overlay.Children.Add(h);
            }
        }
        if (Tool == PdfTool.EditObjects)
            for (var p = 0; p < _sizes.Count; p++)
                if (Visible(p))
                    foreach (var o in Objects(p).Where(o => o.Kind is PdfObjectKind.Text or PdfObjectKind.Image))
                        Box(p, o.Bounds, null, new SolidColorBrush(Color.FromArgb(70, accent.R, accent.G, accent.B)), 0.6);

        // Vista previa de la herramienta (rectángulo, línea, trazo)
        if (_dragging && _dragPage >= 0 && !_preview.IsEmpty && (IsRectTool(Tool) || Tool is PdfTool.Line or PdfTool.Arrow))
        {
            if (Tool is PdfTool.Line or PdfTool.Arrow)
            {
                var a = ToSurface(_dragPage, _lineStart);
                var b = ToSurface(_dragPage, _lineEnd);
                _overlay.Children.Add(new Line { X1 = a.X, Y1 = a.Y, X2 = b.X, Y2 = b.Y, Stroke = new SolidColorBrush(InkColor), StrokeThickness = InkWidth * Scale, IsHitTestVisible = false });
            }
            else Box(_dragPage, _preview, new SolidColorBrush(Color.FromArgb(30, accent.R, accent.G, accent.B)), new SolidColorBrush(accent), 1, Tool == PdfTool.Ellipse ? new DoubleCollection { 2, 2 } : null);
        }
        if (Tool == PdfTool.Ink && _ink.Count > 1 && _dragPage >= 0)
        {
            var figure = new PathFigure { StartPoint = ToSurface(_dragPage, _ink[0]) };
            figure.Segments.Add(new PolyLineSegment(_ink.Skip(1).Select(p => ToSurface(_dragPage, p)), true));
            _overlay.Children.Add(new Path { Data = new PathGeometry(new[] { figure }), Stroke = new SolidColorBrush(InkColor), StrokeThickness = InkWidth * Scale, StrokeLineJoin = PenLineJoin.Round, StrokeStartLineCap = PenLineCap.Round, StrokeEndLineCap = PenLineCap.Round, IsHitTestVisible = false });
        }

        // Campos de formulario editables
        if (FillForms && Tool == PdfTool.Select)
            foreach (var field in Fields)
                if (field.PageIndex < _sizes.Count && Visible(field.PageIndex)) AddFieldControl(field);

        if (keep is not null) _overlay.Children.Add(keep);
    }

    private void AddFieldControl(PdfFormField field)
    {
        if (field.ReadOnly || field.Kind is PdfFieldKind.Signature or PdfFieldKind.PushButton) return;
        var r = ToSurface(field.PageIndex, field.Bounds);
        FrameworkElement control;
        var fontSize = Math.Max(7, (field.FontSize > 0 ? field.FontSize : Math.Min(12, field.Bounds.Height * 0.6)) * Scale);
        var fill = new SolidColorBrush(Color.FromArgb(0x30, 0x33, 0x66, 0xCC));
        switch (field.Kind)
        {
            case PdfFieldKind.Text:
            {
                var box = new TextBox
                {
                    Text = field.Value,
                    FontSize = fontSize,
                    AcceptsReturn = field.Multiline,
                    TextWrapping = field.Multiline ? TextWrapping.Wrap : TextWrapping.NoWrap,
                    Background = fill,
                    BorderThickness = new Thickness(0),
                    Padding = new Thickness(1, 0, 1, 0),
                    VerticalContentAlignment = field.Multiline ? VerticalAlignment.Top : VerticalAlignment.Center,
                    ToolTip = field.Name,
                };
                var original = field.Value;
                void Commit()
                {
                    if (box.Text != original)
                    {
                        original = box.Text;
                        Host?.OnFormValue(field.PageIndex, field.AnnotIndex, box.Text);
                    }
                }
                box.LostKeyboardFocus += (_, _) => Commit();
                box.KeyDown += (_, e) => { if (e.Key == Key.Enter && !field.Multiline) { Commit(); e.Handled = true; } };
                AutoCorrectHook.Attach(box, () => AutoCorrect);
                control = box;
                break;
            }
            case PdfFieldKind.CheckBox or PdfFieldKind.Radio:
            {
                var area = new Border { Background = new SolidColorBrush(Color.FromArgb(0x18, 0x33, 0x66, 0xCC)), Cursor = Cursors.Hand, ToolTip = field.Name };
                area.MouseLeftButtonUp += (_, e) =>
                {
                    e.Handled = true;
                    Host?.OnFormValue(field.PageIndex, field.AnnotIndex, field.Kind == PdfFieldKind.Radio ? "true" : field.Checked ? "false" : "true");
                };
                area.MouseLeftButtonDown += (_, e) => e.Handled = true;
                control = area;
                break;
            }
            case PdfFieldKind.ComboBox:
            {
                var combo = new ComboBox { ItemsSource = field.Options, SelectedItem = field.Options.Contains(field.Value) ? field.Value : null, FontSize = fontSize, Background = fill, BorderThickness = new Thickness(0), ToolTip = field.Name, Padding = new Thickness(2, 0, 2, 0) };
                combo.SelectionChanged += (_, _) =>
                {
                    if (combo.SelectedItem is string s && s != field.Value) Host?.OnFormValue(field.PageIndex, field.AnnotIndex, s);
                };
                control = combo;
                break;
            }
            case PdfFieldKind.ListBox:
            {
                var list = new ListBox { ItemsSource = field.Options, SelectedItem = field.Options.Contains(field.Value) ? field.Value : null, FontSize = fontSize, Background = fill, BorderThickness = new Thickness(0), ToolTip = field.Name };
                list.SelectionChanged += (_, _) =>
                {
                    if (list.SelectedItem is string s && s != field.Value) Host?.OnFormValue(field.PageIndex, field.AnnotIndex, s);
                };
                control = list;
                break;
            }
            default:
                return;
        }
        control.Width = Math.Max(4, r.Width);
        control.Height = Math.Max(4, r.Height);
        Canvas.SetLeft(control, r.X);
        Canvas.SetTop(control, r.Y);
        control.PreviewMouseLeftButtonDown += (_, e) => e.Handled = false;
        control.MouseLeftButtonDown += (_, e) => e.Handled = true;
        _overlay.Children.Add(control);
    }
}

/// <summary>Autocorrección al escribir en un TextBox (mayúscula inicial, tildes, dobles espacios, lista de reemplazos).</summary>
internal static class AutoCorrectHook
{
    public static void Attach(TextBox box, Func<AutoCorrectEngine?> engine)
    {
        var applying = false;
        box.TextChanged += (_, e) =>
        {
            if (applying || !box.IsKeyboardFocused || engine() is not { Options.Enabled: true } ac) return;
            var change = e.Changes.FirstOrDefault();
            if (change is null || change.AddedLength != 1 || change.RemovedLength > 0 || change.Offset >= box.Text.Length) return;
            var ch = box.Text[change.Offset];
            if (!AutoCorrectEngine.IsWordTerminator(ch)) return;
            var lineStart = change.Offset == 0 ? 0 : box.Text.LastIndexOf('\n', change.Offset - 1) + 1;
            var before = box.Text[lineStart..change.Offset];
            void Replace(int start, int length, string text)
            {
                var caret = box.CaretIndex;
                applying = true;
                try
                {
                    box.Select(start, length);
                    box.SelectedText = text;
                    box.CaretIndex = Math.Max(0, caret + text.Length - length);
                }
                finally
                {
                    applying = false;
                }
            }
            if (ch == ' ' && ac.ShouldSuppressSpace(before))
            {
                Replace(change.Offset, 1, "");
                return;
            }
            if (ac.OnWordCompleted(before) is { } fix) Replace(lineStart + fix.Start, fix.Length, fix.Replacement);
        };
    }
}
