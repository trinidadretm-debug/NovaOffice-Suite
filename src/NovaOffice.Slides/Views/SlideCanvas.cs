using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Effects;
using System.Windows.Shapes;
using NovaOffice.Proofing;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Rendering;
using NovaOffice.Writer.Editing;
using NovaOffice.Writer.Model;
using MediaElement = NovaOffice.Slides.Engine.MediaElement;

namespace NovaOffice.Slides.Views;

/// <summary>Lo que el lienzo necesita del modelo de vista (deshacer, comandos, menús).</summary>
public interface ISlideEditorHost
{
    /// <summary>Registra un cambio ya aplicado (para deshacerlo se vuelve a <paramref name="before"/>).</summary>
    void PushChange(string description, Presentation before);
    void Commit(string description, Action change);
    void OnTextEditing();
    void ExecuteKeyCommand(string command);
    ContextMenu? BuildContextMenu(SlideElement? element);
    void EditChart(ChartElement chart);
    ProofingService Proofing { get; }
    bool SpellEnabled { get; }
}

/// <summary>
/// Lienzo de edición: dibuja la diapositiva actual con zoom y permite seleccionar, mover, cambiar el
/// tamaño, girar, dibujar formas nuevas y editar texto (con revisión ortográfica y autocorrección).
/// </summary>
public sealed class SlideCanvas : Grid
{
    private enum DragMode { None, Pending, Move, Resize, Rotate, LineEnd, RubberBand, Insert }

    private readonly ScrollViewer _scroll;
    private readonly Grid _centerer;
    private readonly Border _paper;
    private readonly Canvas _surface;
    private readonly ContentControl _slideHost = new() { Focusable = false, IsHitTestVisible = false };
    private readonly SelectionOverlay _overlay = new();
    private readonly Grid _editorHost = new() { Visibility = Visibility.Collapsed };
    private readonly RichTextBox _editor;
    private readonly WriterDocumentModel _editorModel = new();
    private AnnotationAdorner? _adorner;
    private ProofingController? _proofing;
    private readonly List<SlideElement> _selection = new();
    private readonly Dictionary<SlideElement, FrameworkElement> _visuals = new();

    private ISlideEditorHost? _host;
    private Presentation? _presentation;
    private Slide? _slide;
    private double _zoom = 1;
    private bool _fit = true;

    // Arrastre
    private DragMode _mode;
    private Point _start;
    private Presentation? _before;
    private List<(SlideElement Element, Rect Bounds)> _originals = new();
    private int _handle;
    private double _startAngle;
    private bool _lineStartEnd;

    // Edición de texto
    private ShapeElement? _editShape;
    private TableElement? _editTable;
    private int _editRow, _editCol;
    private FlowConvert.Context? _editContext;

    public SlideCanvas()
    {
        Focusable = true;
        FocusVisualStyle = null;
        SetResourceReference(BackgroundProperty, "Brush.TabStrip");
        ClipToBounds = true;

        _surface = new Canvas { ClipToBounds = false };
        _surface.Children.Add(_slideHost);
        _editor = new RichTextBox
        {
            Background = Brushes.Transparent,
            BorderThickness = new Thickness(0),
            Padding = new Thickness(0),
            AcceptsTab = false,
            AcceptsReturn = true,
            IsDocumentEnabled = false,
            VerticalScrollBarVisibility = ScrollBarVisibility.Disabled,
            HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
            FocusVisualStyle = null,
            CaretBrush = Brushes.Black,
            Document = _editorModel.Document,
            UndoLimit = -1,
        };
        _editorHost.Children.Add(_editor);
        _surface.Children.Add(_editorHost);
        _surface.Children.Add(_overlay);
        _overlay.IsHitTestVisible = false;
        _editor.TextChanged += (_, _) => { if (_editorHost.IsVisible) _host?.OnTextEditing(); };
        _editor.PreviewKeyDown += OnEditorKeyDown;

        _paper = new Border
        {
            Child = _surface,
            Effect = new DropShadowEffect { BlurRadius = 14, ShadowDepth = 2, Opacity = 0.25, Direction = 270 },
            HorizontalAlignment = HorizontalAlignment.Center,
            VerticalAlignment = VerticalAlignment.Center,
            Margin = new Thickness(28),
        };
        _centerer = new Grid { Children = { _paper } };
        _scroll = new ScrollViewer
        {
            HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            Content = _centerer,
            Focusable = false,
        };
        Children.Add(_scroll);
        SizeChanged += (_, _) => { if (_fit) ApplyFit(); UpdateCentering(); };
        _scroll.ScrollChanged += (_, _) => UpdateCentering();
        Loaded += (_, _) => AttachAdorner();
    }

    public event EventHandler? SelectionChanged;
    public event EventHandler? ZoomChanged;
    public event EventHandler? InsertCompleted;
    public event EventHandler? EditingChanged;

    public IReadOnlyList<SlideElement> Selection => _selection;
    public SlideElement? Primary => _selection.Count == 1 ? _selection[0] : null;
    public Slide? Slide => _slide;
    public bool IsEditingText => _editorHost.Visibility == Visibility.Visible;
    public RichTextBox Editor => _editor;
    public ShapeElement? EditingShape => _editShape;
    public double Zoom => _zoom;
    public bool FitToWindow => _fit;
    public bool ShowGrid { get => _overlay.ShowGrid; set { _overlay.ShowGrid = value; _overlay.InvalidateVisual(); } }

    /// <summary>Forma a dibujar con el siguiente arrastre (o null). <see cref="InsertTextBox"/> dibuja un cuadro de texto.</summary>
    public ShapeGeometry? InsertShape { get; set; }
    public bool InsertTextBox { get; set; }

    public void Attach(ISlideEditorHost host)
    {
        _host = host;
        _proofing = null;
        AttachAdorner();
    }

    private void AttachAdorner()
    {
        if (_host is null || _proofing is not null) return;
        if (AdornerLayer.GetAdornerLayer(_editor) is not { } layer) return;
        _adorner = new AnnotationAdorner(_editor);
        layer.Add(_adorner);
        _proofing = new ProofingController(_editor, _editorModel, _host.Proofing, _adorner) { Enabled = _host.SpellEnabled };
    }

    public bool SpellEnabled
    {
        set { if (_proofing is not null) _proofing.Enabled = value; }
    }

    // ─────────────────────────────── Diapositiva y zoom ───────────────────────────────

    public void SetSlide(Presentation presentation, Slide? slide)
    {
        if (IsEditingText) EndTextEdit();
        var sameSlide = ReferenceEquals(slide, _slide);
        _presentation = presentation;
        _slide = slide;
        if (!sameSlide) _selection.Clear();
        Refresh();
        if (!sameSlide) SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>Vuelve a dibujar la diapositiva (tras un cambio del modelo). Conserva la selección por identificador.</summary>
    public void Refresh()
    {
        if (_presentation is null) return;
        _surface.Width = _presentation.SlideWidth;
        _surface.Height = _presentation.SlideHeight;
        if (_slide is null)
        {
            _slideHost.Content = null;
            _overlay.Update(this);
            return;
        }
        var ids = _selection.Select(e => e.Id).ToHashSet();
        _selection.Clear();
        _selection.AddRange(_slide.Elements.Where(e => ids.Contains(e.Id)));

        _visuals.Clear();
        var canvas = SlideRenderer.Build(_slide, _presentation, new SlideRenderOptions { ShowPrompts = true, Visuals = _visuals, Skip = _editShape });
        if (_editShape is not null)
        {
            // La forma en edición se dibuja sin texto (lo muestra el editor encima).
            var clone = (ShapeElement)_editShape.Clone();
            clone.Text = new TextBody();
            var index = _slide.Elements.IndexOf(_editShape);
            var visual = SlideRenderer.ElementVisual(clone, _presentation.Theme, new SlideRenderOptions());
            canvas.Children.Insert(Math.Min(canvas.Children.Count, Math.Max(0, index) + PptxDecorationCount()), visual);
        }
        _slideHost.Content = canvas;
        _overlay.Update(this);
        if (_fit) ApplyFit();
    }

    private int PptxDecorationCount() => _presentation is null || _slide is null ? 0 : Engine.IO.PptxWriter.BackgroundElements(_slide, _presentation).Count;

    public void SetZoom(double zoom)
    {
        _fit = false;
        _zoom = Math.Clamp(zoom, 0.1, 4);
        _surface.LayoutTransform = new ScaleTransform(_zoom, _zoom);
        _overlay.Update(this);
        ZoomChanged?.Invoke(this, EventArgs.Empty);
    }

    public void ZoomToFit()
    {
        _fit = true;
        ApplyFit();
    }

    private void ApplyFit()
    {
        if (_presentation is null || ActualWidth < 50 || ActualHeight < 50) return;
        var zoom = Math.Min((ActualWidth - 64) / _presentation.SlideWidth, (ActualHeight - 64) / _presentation.SlideHeight);
        zoom = Math.Clamp(zoom, 0.1, 4);
        if (Math.Abs(zoom - _zoom) < 0.001 && _surface.LayoutTransform is ScaleTransform) return;
        _zoom = zoom;
        _surface.LayoutTransform = new ScaleTransform(_zoom, _zoom);
        _overlay.Update(this);
        ZoomChanged?.Invoke(this, EventArgs.Empty);
    }

    private void UpdateCentering()
    {
        _centerer.MinWidth = Math.Max(0, _scroll.ViewportWidth);
        _centerer.MinHeight = Math.Max(0, _scroll.ViewportHeight);
    }

    // ─────────────────────────────── Selección ───────────────────────────────

    public void Select(IEnumerable<SlideElement> elements)
    {
        if (IsEditingText) EndTextEdit();
        _selection.Clear();
        _selection.AddRange(elements.Distinct());
        _overlay.Update(this);
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    public void ClearSelection() => Select(Array.Empty<SlideElement>());

    public void SelectAll()
    {
        if (_slide is not null) Select(_slide.Elements);
    }

    public Rect BoundsOf(SlideElement e) => new(e.X, e.Y, Math.Max(e.Width, 0.01), Math.Max(e.Height, 0.01));

    internal Rect SelectionBounds()
    {
        if (_selection.Count == 0) return Rect.Empty;
        var r = RotatedBounds(_selection[0]);
        foreach (var e in _selection.Skip(1)) r.Union(RotatedBounds(e));
        return r;
    }

    private static Rect RotatedBounds(SlideElement e)
    {
        var rect = new Rect(e.X, e.Y, Math.Max(e.Width, 0.01), Math.Max(e.Height, 0.01));
        if (Math.Abs(e.Rotation) < 0.01) return rect;
        var c = new Point(rect.X + rect.Width / 2, rect.Y + rect.Height / 2);
        var pts = new[] { rect.TopLeft, rect.TopRight, rect.BottomRight, rect.BottomLeft }.Select(p => Rotate(p, c, e.Rotation)).ToList();
        return new Rect(new Point(pts.Min(p => p.X), pts.Min(p => p.Y)), new Point(pts.Max(p => p.X), pts.Max(p => p.Y)));
    }

    internal static Point Rotate(Point p, Point center, double degrees)
    {
        var a = degrees * Math.PI / 180;
        var dx = p.X - center.X;
        var dy = p.Y - center.Y;
        return new Point(center.X + dx * Math.Cos(a) - dy * Math.Sin(a), center.Y + dx * Math.Sin(a) + dy * Math.Cos(a));
    }

    internal static (Point A, Point B) LineEnds(SlideElement e)
    {
        var a = new Point(e.FlipH ? e.X + e.Width : e.X, e.FlipV ? e.Y + e.Height : e.Y);
        var b = new Point(e.FlipH ? e.X : e.X + e.Width, e.FlipV ? e.Y : e.Y + e.Height);
        return (a, b);
    }

    private SlideElement? HitTest(Point p)
    {
        if (_slide is null) return null;
        var tolerance = 5 / _zoom;
        for (var i = _slide.Elements.Count - 1; i >= 0; i--)
        {
            var e = _slide.Elements[i];
            if (e is ShapeElement { IsLine: true })
            {
                var (a, b) = LineEnds(e);
                if (DistanceToSegment(p, a, b) <= Math.Max(tolerance, ((ShapeElement)e).LineWidth / 2 + 2 / _zoom)) return e;
                continue;
            }
            var center = new Point(e.X + e.Width / 2, e.Y + e.Height / 2);
            var local = Rotate(p, center, -e.Rotation);
            if (new Rect(e.X, e.Y, e.Width, e.Height).Contains(local)) return e;
        }
        return null;
    }

    private static double DistanceToSegment(Point p, Point a, Point b)
    {
        var ab = b - a;
        var len = ab.LengthSquared;
        if (len < 1e-9) return (p - a).Length;
        var t = Math.Clamp(Vector.Multiply(p - a, ab) / len, 0, 1);
        return (p - (a + t * ab)).Length;
    }

    /// <summary>Asas de la selección: 0-7 cambian el tamaño (desde arriba a la izquierda en el sentido del reloj), 8 gira.</summary>
    internal List<(int Id, Point Position, int Hx, int Hy)> Handles()
    {
        var list = new List<(int, Point, int, int)>();
        if (_selection.Count == 0) return list;
        if (_selection.Count == 1 && _selection[0] is ShapeElement { IsLine: true } line)
        {
            var (a, b) = LineEnds(line);
            list.Add((20, a, 0, 0));
            list.Add((21, b, 0, 0));
            return list;
        }
        var single = _selection.Count == 1 ? _selection[0] : null;
        var rect = single is not null ? BoundsOf(single) : SelectionBounds();
        var angle = single?.Rotation ?? 0;
        var c = new Point(rect.X + rect.Width / 2, rect.Y + rect.Height / 2);
        (int, int)[] dirs = { (-1, -1), (0, -1), (1, -1), (1, 0), (1, 1), (0, 1), (-1, 1), (-1, 0) };
        for (var i = 0; i < dirs.Length; i++)
        {
            var (hx, hy) = dirs[i];
            var p = new Point(c.X + hx * rect.Width / 2, c.Y + hy * rect.Height / 2);
            list.Add((i, Rotate(p, c, angle), hx, hy));
        }
        if (single is not null && single is not TableElement)
            list.Add((8, Rotate(new Point(c.X, rect.Y - 22 / _zoom), c, angle), 0, -1));
        return list;
    }

    private int HandleAt(Point p)
    {
        var tolerance = 6 / _zoom;
        foreach (var (id, position, _, _) in Handles())
            if ((position - p).Length <= tolerance) return id;
        return -1;
    }

    // ─────────────────────────────── Ratón ───────────────────────────────

    protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonDown(e);
        if (_presentation is null || _slide is null) return;
        var p = e.GetPosition(_surface);
        if (IsEditingText)
        {
            var hostRect = new Rect(Canvas.GetLeft(_editorHost), Canvas.GetTop(_editorHost), _editorHost.Width, _editorHost.Height);
            if (hostRect.Contains(p)) return;
            EndTextEdit();
        }
        Focus();
        _start = p;

        if (InsertShape is not null || InsertTextBox)
        {
            _mode = DragMode.Insert;
            CaptureMouse();
            e.Handled = true;
            return;
        }

        var handle = HandleAt(p);
        if (handle >= 0)
        {
            BeginDrag(handle == 8 ? DragMode.Rotate : handle >= 20 ? DragMode.LineEnd : DragMode.Resize);
            _handle = handle;
            _lineStartEnd = handle == 20;
            if (handle == 8 && Primary is { } r)
            {
                var c = new Point(r.X + r.Width / 2, r.Y + r.Height / 2);
                _startAngle = Math.Atan2(p.Y - c.Y, p.X - c.X) * 180 / Math.PI - r.Rotation;
            }
            e.Handled = true;
            return;
        }

        var hit = HitTest(p);
        if (e.ClickCount == 2 && hit is not null)
        {
            Select(new[] { hit });
            switch (hit)
            {
                case ShapeElement { IsLine: false } shape:
                    BeginTextEdit(shape, caretAt: p);
                    break;
                case TableElement table when CellAt(table, p) is var (row, col):
                    BeginCellEdit(table, row, col);
                    break;
                case ChartElement chart:
                    _host?.EditChart(chart);
                    break;
            }
            e.Handled = true;
            return;
        }

        var additive = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) || Keyboard.Modifiers.HasFlag(ModifierKeys.Control);
        if (hit is null)
        {
            if (!additive) ClearSelection();
            _mode = DragMode.RubberBand;
            _overlay.RubberBand = new Rect(p, p);
            CaptureMouse();
            e.Handled = true;
            return;
        }

        if (additive)
        {
            var list = _selection.ToList();
            if (!list.Remove(hit)) list.Add(hit);
            Select(list);
            e.Handled = true;
            return;
        }
        if (!_selection.Contains(hit)) Select(new[] { hit });
        BeginDrag(DragMode.Pending);
        e.Handled = true;
    }

    private void BeginDrag(DragMode mode)
    {
        _mode = mode;
        _before = _presentation!.Clone();
        _originals = _selection.Select(s => (s, new Rect(s.X, s.Y, s.Width, s.Height))).ToList();
        CaptureMouse();
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        if (_presentation is null || _slide is null) return;
        var p = e.GetPosition(_surface);
        if (_mode == DragMode.None)
        {
            UpdateCursor(p);
            return;
        }
        if (e.LeftButton != MouseButtonState.Pressed)
        {
            FinishDrag(p);
            return;
        }
        switch (_mode)
        {
            case DragMode.Pending:
                if ((p - _start).Length * _zoom >= 3) _mode = DragMode.Move;
                break;
            case DragMode.Move:
                DoMove(p);
                break;
            case DragMode.Resize:
                DoResize(p);
                break;
            case DragMode.Rotate:
                DoRotate(p);
                break;
            case DragMode.LineEnd:
                DoLineEnd(p);
                break;
            case DragMode.RubberBand:
                _overlay.RubberBand = new Rect(_start, p);
                _overlay.InvalidateVisual();
                break;
            case DragMode.Insert:
                var r = new Rect(_start, p);
                if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) && InsertShape is not (ShapeGeometry.Line or ShapeGeometry.Arrow))
                {
                    var side = Math.Max(r.Width, r.Height);
                    r = new Rect(_start, new Point(_start.X + Math.Sign(p.X - _start.X) * side, _start.Y + Math.Sign(p.Y - _start.Y) * side));
                }
                _overlay.InsertPreview = r;
                _overlay.InsertIsLine = InsertShape is ShapeGeometry.Line or ShapeGeometry.Arrow;
                _overlay.InsertLine = (_start, p);
                _overlay.InvalidateVisual();
                break;
        }
    }

    private void UpdateCursor(Point p)
    {
        if (InsertShape is not null || InsertTextBox)
        {
            Cursor = Cursors.Cross;
            return;
        }
        var handle = HandleAt(p);
        if (handle >= 0)
        {
            Cursor = handle switch
            {
                8 => Cursors.Hand,
                20 or 21 => Cursors.Cross,
                0 or 4 => Cursors.SizeNWSE,
                2 or 6 => Cursors.SizeNESW,
                1 or 5 => Cursors.SizeNS,
                _ => Cursors.SizeWE,
            };
            return;
        }
        var hit = HitTest(p);
        Cursor = hit is not null && _selection.Contains(hit) ? Cursors.SizeAll : hit is not null ? Cursors.Hand : Cursors.Arrow;
    }

    private void DoMove(Point p)
    {
        var dx = p.X - _start.X;
        var dy = p.Y - _start.Y;
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift))
        {
            if (Math.Abs(dx) > Math.Abs(dy)) dy = 0;
            else dx = 0;
        }
        var union = Rect.Empty;
        foreach (var (_, b) in _originals) union.Union(b);
        _overlay.Guides.Clear();
        if (!Keyboard.Modifiers.HasFlag(ModifierKeys.Alt))
        {
            var moved = new Rect(union.X + dx, union.Y + dy, union.Width, union.Height);
            var (sx, gx) = Snap(new[] { moved.Left, moved.Left + moved.Width / 2, moved.Right }, VerticalTargets());
            var (sy, gy) = Snap(new[] { moved.Top, moved.Top + moved.Height / 2, moved.Bottom }, HorizontalTargets());
            dx += sx;
            dy += sy;
            if (gx is { } x) _overlay.Guides.Add((new Point(x, 0), new Point(x, _presentation!.SlideHeight)));
            if (gy is { } y) _overlay.Guides.Add((new Point(0, y), new Point(_presentation!.SlideWidth, y)));
        }
        foreach (var (element, bounds) in _originals)
        {
            element.Offset(bounds.X + dx - element.X, bounds.Y + dy - element.Y);
            if (_visuals.TryGetValue(element, out var visual))
            {
                Canvas.SetLeft(visual, element.X);
                Canvas.SetTop(visual, element.Y);
            }
        }
        _overlay.Update(this);
    }

    private IEnumerable<double> VerticalTargets()
    {
        yield return 0;
        yield return _presentation!.SlideWidth / 2;
        yield return _presentation.SlideWidth;
        foreach (var e in _slide!.Elements.Where(e => !_selection.Contains(e)))
        {
            yield return e.X;
            yield return e.X + e.Width / 2;
            yield return e.Right;
        }
    }

    private IEnumerable<double> HorizontalTargets()
    {
        yield return 0;
        yield return _presentation!.SlideHeight / 2;
        yield return _presentation.SlideHeight;
        foreach (var e in _slide!.Elements.Where(e => !_selection.Contains(e)))
        {
            yield return e.Y;
            yield return e.Y + e.Height / 2;
            yield return e.Bottom;
        }
    }

    private (double Delta, double? Guide) Snap(double[] edges, IEnumerable<double> targets)
    {
        var threshold = 5 / _zoom;
        double best = threshold + 1;
        double delta = 0;
        double? guide = null;
        foreach (var t in targets)
        foreach (var edge in edges)
        {
            var d = t - edge;
            if (Math.Abs(d) < Math.Abs(best) && Math.Abs(d) <= threshold)
            {
                best = d;
                delta = d;
                guide = t;
            }
        }
        return (delta, guide);
    }

    private void DoResize(Point p)
    {
        var handle = Handles().FirstOrDefault(h => h.Id == _handle);
        var (hx, hy) = (handle.Hx, handle.Hy);
        if (_originals.Count == 1)
        {
            var (element, b) = _originals[0];
            var angle = element.Rotation;
            var c0 = new Point(b.X + b.Width / 2, b.Y + b.Height / 2);
            var d = p - _start;
            var local = Rotate(new Point(d.X, d.Y), new Point(0, 0), -angle);
            var w = b.Width + hx * local.X;
            var h = b.Height + hy * local.Y;
            var keepAspect = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) ^ (element is PictureElement or MediaElement or GroupElement && hx != 0 && hy != 0);
            if (keepAspect && hx != 0 && hy != 0 && b.Width > 0 && b.Height > 0)
            {
                var scale = Math.Max(w / b.Width, h / b.Height);
                w = b.Width * scale;
                h = b.Height * scale;
            }
            w = Math.Max(4, w);
            h = Math.Max(element is TableElement ? 12 : 4, h);
            var anchor = Rotate(new Point(c0.X - hx * b.Width / 2, c0.Y - hy * b.Height / 2), c0, angle);
            var offset = Rotate(new Point(hx * w / 2, hy * h / 2), new Point(0, 0), angle);
            var center = new Point(anchor.X + offset.X, anchor.Y + offset.Y);
            element.SetBounds(center.X - w / 2, center.Y - h / 2, w, h);
        }
        else
        {
            var union = Rect.Empty;
            foreach (var (_, b) in _originals) union.Union(b);
            var left = hx < 0 ? Math.Min(p.X, union.Right - 4) : union.Left;
            var right = hx > 0 ? Math.Max(p.X, union.Left + 4) : union.Right;
            var top = hy < 0 ? Math.Min(p.Y, union.Bottom - 4) : union.Top;
            var bottom = hy > 0 ? Math.Max(p.Y, union.Top + 4) : union.Bottom;
            var sx = (right - left) / union.Width;
            var sy = (bottom - top) / union.Height;
            foreach (var (element, b) in _originals)
                element.SetBounds(left + (b.X - union.X) * sx, top + (b.Y - union.Y) * sy, b.Width * sx, b.Height * sy);
        }
        Refresh();
    }

    private void DoRotate(Point p)
    {
        if (Primary is not { } e) return;
        var c = new Point(e.X + e.Width / 2, e.Y + e.Height / 2);
        var angle = Math.Atan2(p.Y - c.Y, p.X - c.X) * 180 / Math.PI - _startAngle;
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift)) angle = Math.Round(angle / 15) * 15;
        angle = ((angle % 360) + 360) % 360;
        if (Math.Abs(angle) < 2 || Math.Abs(angle - 360) < 2) angle = 0;
        e.Rotation = Math.Round(angle, 1);
        Refresh();
    }

    private void DoLineEnd(Point p)
    {
        if (Primary is not ShapeElement line) return;
        var (a, b) = LineEnds(line);
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift))
        {
            var fixedPoint = _lineStartEnd ? b : a;
            var v = p - fixedPoint;
            var angle = Math.Round(Math.Atan2(v.Y, v.X) / (Math.PI / 4)) * (Math.PI / 4);
            p = fixedPoint + new Vector(Math.Cos(angle), Math.Sin(angle)) * v.Length;
        }
        if (_lineStartEnd) a = p;
        else b = p;
        SetLine(line, a, b);
        Refresh();
    }

    private static void SetLine(SlideElement line, Point a, Point b)
    {
        line.X = Math.Min(a.X, b.X);
        line.Y = Math.Min(a.Y, b.Y);
        line.Width = Math.Max(0.01, Math.Abs(b.X - a.X));
        line.Height = Math.Abs(b.Y - a.Y);
        line.FlipH = a.X > b.X;
        line.FlipV = a.Y > b.Y;
    }

    protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
    {
        base.OnMouseLeftButtonUp(e);
        FinishDrag(e.GetPosition(_surface));
    }

    private void FinishDrag(Point p)
    {
        var mode = _mode;
        _mode = DragMode.None;
        if (IsMouseCaptured) ReleaseMouseCapture();
        _overlay.Guides.Clear();
        switch (mode)
        {
            case DragMode.Move:
                Push("Mover");
                break;
            case DragMode.Resize:
                Push("Cambiar tamaño");
                break;
            case DragMode.Rotate:
                Push("Girar");
                break;
            case DragMode.LineEnd:
                Push("Ajustar línea");
                break;
            case DragMode.RubberBand:
                var band = _overlay.RubberBand;
                _overlay.RubberBand = null;
                if (band is { } r && _slide is not null && r.Width * _zoom > 2 && r.Height * _zoom > 2)
                {
                    var inside = _slide.Elements.Where(el => r.Contains(RotatedBounds(el))).ToList();
                    var list = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) || Keyboard.Modifiers.HasFlag(ModifierKeys.Control) ? _selection.Union(inside) : inside;
                    Select(list.ToList());
                }
                break;
            case DragMode.Insert:
                CompleteInsert(p);
                break;
        }
        _before = null;
        _overlay.Update(this);
    }

    private void Push(string description)
    {
        if (_before is null || _host is null) return;
        _host.PushChange(description, _before);
    }

    private void CompleteInsert(Point p)
    {
        _overlay.InsertPreview = null;
        if (_slide is null || _host is null || _presentation is null) return;
        var geometry = InsertShape;
        var textBox = InsertTextBox;
        InsertShape = null;
        InsertTextBox = false;
        var r = new Rect(_start, p);
        var dragged = r.Width * _zoom > 4 || r.Height * _zoom > 4;
        ShapeElement shape;
        if (textBox)
        {
            if (!dragged) r = new Rect(_start.X, _start.Y, 320, 44);
            shape = SlideFactory.TextBox(r.X, r.Y, Math.Max(40, r.Width), Math.Max(30, r.Height));
            shape.Text.Wrap = true;
        }
        else
        {
            var g = geometry ?? ShapeGeometry.Rectangle;
            if (g is ShapeGeometry.Line or ShapeGeometry.Arrow)
            {
                var end = dragged ? p : new Point(_start.X + 200, _start.Y);
                shape = SlideFactory.Shape(g, 0, 0, 1, 1);
                SetLine(shape, _start, end);
            }
            else
            {
                if (!dragged) r = new Rect(_start.X - 80, _start.Y - 60, 160, 120);
                else if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift))
                {
                    var side = Math.Max(r.Width, r.Height);
                    r = new Rect(r.X, r.Y, side, side);
                }
                shape = SlideFactory.Shape(g, r.X, r.Y, Math.Max(8, r.Width), Math.Max(8, r.Height));
            }
        }
        _host.Commit(textBox ? "Insertar cuadro de texto" : "Insertar forma", () =>
        {
            shape.Id = _slide.NextElementId();
            _slide.Elements.Add(shape);
        });
        Refresh();
        Select(new[] { shape });
        InsertCompleted?.Invoke(this, EventArgs.Empty);
        if (textBox) BeginTextEdit(shape);
    }

    protected override void OnMouseRightButtonUp(MouseButtonEventArgs e)
    {
        base.OnMouseRightButtonUp(e);
        if (IsEditingText || _host is null) return;
        var p = e.GetPosition(_surface);
        var hit = HitTest(p);
        if (hit is not null && !_selection.Contains(hit)) Select(new[] { hit });
        if (hit is null) ClearSelection();
        if (_host.BuildContextMenu(hit) is { } menu)
        {
            menu.PlacementTarget = this;
            menu.IsOpen = true;
            e.Handled = true;
        }
    }

    protected override void OnMouseWheel(MouseWheelEventArgs e)
    {
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control))
        {
            SetZoom(_zoom * (e.Delta > 0 ? 1.1 : 1 / 1.1));
            e.Handled = true;
            return;
        }
        base.OnMouseWheel(e);
    }

    // ─────────────────────────────── Teclado ───────────────────────────────

    protected override void OnPreviewKeyDown(KeyEventArgs e)
    {
        base.OnPreviewKeyDown(e);
        if (IsEditingText || e.Handled || _host is null) return;
        var ctrl = Keyboard.Modifiers.HasFlag(ModifierKeys.Control);
        var shift = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);
        var key = e.Key == Key.System ? e.SystemKey : e.Key;
        string? command = key switch
        {
            Key.Delete or Key.Back when _selection.Count > 0 => "delete",
            Key.C when ctrl => "copy",
            Key.X when ctrl => "cut",
            Key.V when ctrl => "paste",
            Key.D when ctrl => "duplicate",
            Key.A when ctrl => "selectall",
            Key.G when ctrl && shift => "ungroup",
            Key.G when ctrl => "group",
            Key.B when ctrl => "bold",
            Key.I when ctrl => "italic",
            Key.U when ctrl => "underline",
            Key.E when ctrl => "center",
            Key.L when ctrl => "left",
            Key.R when ctrl => "right",
            Key.OemCloseBrackets when ctrl => "grow",
            Key.OemOpenBrackets when ctrl => "shrink",
            Key.PageDown => "nextslide",
            Key.PageUp => "prevslide",
            _ => null,
        };
        if (command is not null)
        {
            _host.ExecuteKeyCommand(command);
            e.Handled = true;
            return;
        }
        switch (key)
        {
            case Key.Escape:
                if (InsertShape is not null || InsertTextBox)
                {
                    InsertShape = null;
                    InsertTextBox = false;
                    InsertCompleted?.Invoke(this, EventArgs.Empty);
                }
                else ClearSelection();
                e.Handled = true;
                break;
            case Key.F2 or Key.Enter when Primary is ShapeElement { IsLine: false } shape:
                BeginTextEdit(shape);
                e.Handled = true;
                break;
            case Key.Enter when Primary is TableElement table:
                BeginCellEdit(table, 0, 0);
                e.Handled = true;
                break;
            case Key.Tab when _slide is { Elements.Count: > 0 }:
                var index = Primary is { } current ? _slide.Elements.IndexOf(current) : -1;
                var next = shift ? (index <= 0 ? _slide.Elements.Count - 1 : index - 1) : (index + 1) % _slide.Elements.Count;
                Select(new[] { _slide.Elements[next] });
                e.Handled = true;
                break;
            case Key.Left or Key.Right or Key.Up or Key.Down when _selection.Count > 0:
                var step = ctrl ? 1 : 6;
                var (dx, dy) = key switch { Key.Left => (-step, 0), Key.Right => (step, 0), Key.Up => (0, -step), _ => (0, step) };
                var targets = _selection.ToList();
                _host.Commit("Mover", () => { foreach (var el in targets) el.Offset(dx, dy); });
                Refresh();
                e.Handled = true;
                break;
        }
    }

    protected override void OnTextInput(TextCompositionEventArgs e)
    {
        base.OnTextInput(e);
        if (IsEditingText || e.Handled || string.IsNullOrEmpty(e.Text) || char.IsControl(e.Text[0])) return;
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
        if (Primary is ShapeElement { IsLine: false } shape)
        {
            BeginTextEdit(shape, replaceWith: e.Text);
            e.Handled = true;
        }
    }

    // ─────────────────────────────── Edición de texto ───────────────────────────────

    private static (int Row, int Col)? CellAt(TableElement table, Point p)
    {
        if (p.X < table.X || p.Y < table.Y) return null;
        var sx = table.Width / Math.Max(1, table.ColumnWidths.Sum());
        var sy = table.Height / Math.Max(1, table.RowHeights.Sum());
        double x = table.X, y = table.Y;
        int col = -1, row = -1;
        for (var c = 0; c < table.ColumnCount; c++)
        {
            x += table.ColumnWidths[c] * sx;
            if (p.X <= x) { col = c; break; }
        }
        for (var r = 0; r < table.RowCount; r++)
        {
            y += table.RowHeights[r] * sy;
            if (p.Y <= y) { row = r; break; }
        }
        return row >= 0 && col >= 0 ? (row, col) : null;
    }

    private static Rect CellRect(TableElement table, int row, int col)
    {
        var sx = table.Width / Math.Max(1, table.ColumnWidths.Sum());
        var sy = table.Height / Math.Max(1, table.RowHeights.Sum());
        var x = table.X + table.ColumnWidths.Take(col).Sum() * sx;
        var y = table.Y + table.RowHeights.Take(row).Sum() * sy;
        return new Rect(x, y, table.ColumnWidths[col] * sx, table.RowHeights[row] * sy);
    }

    public void BeginTextEdit(ShapeElement shape, Point? caretAt = null, string? replaceWith = null, bool selectAll = false)
    {
        if (_presentation is null || _host is null) return;
        if (IsEditingText) EndTextEdit();
        AttachAdorner();
        _editShape = shape;
        _editTable = null;
        var defaultColor = shape.Fill is not null && !shape.IsPlaceholder ? "lt1" : "tx1";
        _editContext = new FlowConvert.Context(shape.Role, _presentation.Theme, defaultColor, false);
        var text = shape.Text;
        ShowEditor(text, new Rect(shape.X, shape.Y, shape.Width, shape.Height), shape.Rotation, null);
        Refresh();
        PlaceCaret(caretAt, replaceWith, selectAll);
    }

    public void BeginCellEdit(TableElement table, int row, int col)
    {
        if (_presentation is null || _host is null) return;
        if (IsEditingText) EndTextEdit();
        AttachAdorner();
        _editShape = null;
        _editTable = table;
        _editRow = row;
        _editCol = col;
        var header = table.HeaderRow && row == 0;
        _editContext = new FlowConvert.Context(PlaceholderRole.None, _presentation.Theme, TableStyle.CellTextColor(table, row), header);
        var body = table.Rows[row][col].Text.Clone();
        body.InsetLeft = body.InsetRight = 7.2;
        body.InsetTop = body.InsetBottom = 3.6;
        ShowEditor(body, CellRect(table, row, col), 0, SlideRenderer.Brush(_presentation.Theme, TableStyle.CellFill(table, _presentation.Theme, row, col)));
        PlaceCaret(null, null, false);
    }

    private void ShowEditor(TextBody body, Rect bounds, double rotation, Brush? background)
    {
        _editor.IsUndoEnabled = false;
        FlowConvert.Load(_editorModel.Document, body, _editContext!);
        _editor.IsUndoEnabled = true;
        _editor.UndoLimit = -1;
        _editor.Background = Brushes.Transparent;
        _editorHost.Background = background ?? Brushes.Transparent;
        _editorHost.Width = Math.Max(10, bounds.Width);
        _editorHost.Height = Math.Max(10, bounds.Height);
        Canvas.SetLeft(_editorHost, bounds.X);
        Canvas.SetTop(_editorHost, bounds.Y);
        _editorHost.RenderTransformOrigin = new Point(0.5, 0.5);
        _editorHost.RenderTransform = Math.Abs(rotation) > 0.01 ? new RotateTransform(rotation) : Transform.Identity;
        _editor.Margin = new Thickness(body.InsetLeft, body.InsetTop, body.InsetRight, body.InsetBottom);
        _editor.VerticalAlignment = body.Anchor switch { VerticalAnchor.Middle => VerticalAlignment.Center, VerticalAnchor.Bottom => VerticalAlignment.Bottom, _ => VerticalAlignment.Top };
        _editor.CaretBrush = SlideRenderer.Brush(_editContext!.Theme, _editContext.DefaultColor);
        _editorHost.Visibility = Visibility.Visible;
        _proofing?.RecheckAll();
        _overlay.Update(this);
        EditingChanged?.Invoke(this, EventArgs.Empty);
    }

    private void PlaceCaret(Point? caretAt, string? replaceWith, bool selectAll)
    {
        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Input, () =>
        {
            _editor.Focus();
            Keyboard.Focus(_editor);
            if (selectAll) _editor.SelectAll();
            else if (caretAt is { } p && _editor.GetPositionFromPoint(_surface.TranslatePoint(p, _editor), true) is { } pointer) _editor.CaretPosition = pointer;
            else _editor.CaretPosition = _editor.Document.ContentEnd;
            if (replaceWith is not null)
            {
                _editor.CaretPosition = _editor.Document.ContentEnd.GetInsertionPosition(LogicalDirection.Backward);
                _editor.Selection.Select(_editor.CaretPosition, _editor.CaretPosition);
                _editor.Selection.Text = replaceWith;
                _editor.CaretPosition = _editor.Selection.End;
                _editor.Selection.Select(_editor.CaretPosition, _editor.CaretPosition);
            }
        });
    }

    /// <summary>Termina la edición de texto y guarda el resultado como un cambio que se puede deshacer.</summary>
    public bool EndTextEdit()
    {
        if (!IsEditingText || _editContext is null || _host is null) return false;
        var context = _editContext;
        var shape = _editShape;
        var table = _editTable;
        var (row, col) = (_editRow, _editCol);
        _editorHost.Visibility = Visibility.Collapsed;
        _editShape = null;
        _editTable = null;
        _editContext = null;
        var changed = false;
        if (shape is not null)
        {
            var body = FlowConvert.Save(_editorModel.Document, shape.Text, context);
            if (!SameText(body, shape.Text))
            {
                _host.Commit("Escribir", () => shape.Text = body);
                changed = true;
            }
        }
        else if (table is not null && row < table.RowCount && col < table.ColumnCount)
        {
            var original = table.Rows[row][col].Text;
            var body = FlowConvert.Save(_editorModel.Document, original, context);
            body.InsetLeft = original.InsetLeft;
            body.InsetRight = original.InsetRight;
            body.InsetTop = original.InsetTop;
            body.InsetBottom = original.InsetBottom;
            if (!SameText(body, original))
            {
                _host.Commit("Escribir en la tabla", () => table.Rows[row][col].Text = body);
                changed = true;
            }
        }
        // Se vacía el editor para que no queden subrayados de revisión dibujados sobre la diapositiva.
        _editor.IsUndoEnabled = false;
        _editorModel.Document.Blocks.Clear();
        _editor.IsUndoEnabled = true;
        _proofing?.RecheckAll();
        _adorner?.InvalidateVisual();
        Refresh();
        Focus();
        EditingChanged?.Invoke(this, EventArgs.Empty);
        return changed;
    }

    /// <summary>Copia del texto en edición aplicada a una presentación (para el autoguardado sin interrumpir).</summary>
    public void ApplyPendingText(Presentation copy, int slideIndex)
    {
        if (!IsEditingText || _editContext is null || slideIndex < 0 || slideIndex >= copy.Slides.Count) return;
        var target = _presentation is not null && ReferenceEquals(_slide, _presentation.Master) ? copy.Master : copy.Slides[slideIndex];
        if (_editShape is not null && target.AllElements().FirstOrDefault(e => e.Id == _editShape.Id) is ShapeElement s)
            s.Text = FlowConvert.Save(_editorModel.Document, _editShape.Text, _editContext);
        else if (_editTable is not null && target.AllElements().FirstOrDefault(e => e.Id == _editTable.Id) is TableElement t
                 && _editRow < t.RowCount && _editCol < t.ColumnCount)
            t.Rows[_editRow][_editCol].Text = FlowConvert.Save(_editorModel.Document, t.Rows[_editRow][_editCol].Text, _editContext);
    }

    private static bool SameText(TextBody a, TextBody b)
    {
        if (a.Paragraphs.Count != b.Paragraphs.Count) return false;
        for (var i = 0; i < a.Paragraphs.Count; i++)
        {
            var pa = a.Paragraphs[i];
            var pb = b.Paragraphs[i];
            if (pa.Align != pb.Align || pa.Bullet != pb.Bullet || pa.Level != pb.Level || pa.Runs.Count != pb.Runs.Count) return false;
            for (var r = 0; r < pa.Runs.Count; r++)
                if (pa.Runs[r].Text != pb.Runs[r].Text || !pa.Runs[r].SameFormat(pb.Runs[r])) return false;
        }
        return true;
    }

    private void OnEditorKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Escape)
        {
            var shape = _editShape;
            var table = _editTable;
            EndTextEdit();
            if (shape is not null) Select(new[] { shape });
            else if (table is not null) Select(new[] { table });
            e.Handled = true;
        }
        else if (e.Key == Key.Tab && _editTable is { } table)
        {
            var (row, col) = (_editRow, _editCol);
            var back = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);
            EndTextEdit();
            var index = row * table.ColumnCount + col + (back ? -1 : 1);
            if (index >= table.RowCount * table.ColumnCount && _host is not null)
            {
                // Tab en la última celda agrega una fila, como en PowerPoint.
                _host.Commit("Insertar fila", () => table.InsertRow(table.RowCount));
                Refresh();
            }
            index = Math.Clamp(index, 0, table.RowCount * table.ColumnCount - 1);
            BeginCellEdit(table, index / table.ColumnCount, index % table.ColumnCount);
            e.Handled = true;
        }
        else if (e.Key == Key.Tab && _editShape is not null)
        {
            // Tab al inicio de un párrafo con viñeta baja un nivel; Mayús+Tab lo sube.
            var paragraph = _editor.CaretPosition.Paragraph;
            if (paragraph?.Parent is ListItem)
            {
                EditingCommands.IncreaseIndentation.Execute(null, _editor);
                if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift)) EditingCommands.DecreaseIndentation.Execute(null, _editor);
                e.Handled = true;
            }
        }
    }
}

/// <summary>Dibuja la selección, las asas, las guías inteligentes, la cuadrícula y la vista previa al insertar.</summary>
internal sealed class SelectionOverlay : FrameworkElement
{
    private static readonly Brush Accent = Freeze(new SolidColorBrush(Color.FromRgb(0xC4, 0x3E, 0x1C)));
    private static readonly Brush HandleFill = Brushes.White;
    private static readonly Brush GuideBrush = Freeze(new SolidColorBrush(Color.FromRgb(0xE8, 0x1E, 0x63)));
    private static readonly Brush BandFill = Freeze(new SolidColorBrush(Color.FromArgb(0x22, 0xC4, 0x3E, 0x1C)));
    private SlideCanvas? _canvas;

    public bool ShowGrid { get; set; }
    public Rect? RubberBand { get; set; }
    public Rect? InsertPreview { get; set; }
    public bool InsertIsLine { get; set; }
    public (Point A, Point B) InsertLine { get; set; }
    public List<(Point A, Point B)> Guides { get; } = new();

    private static Brush Freeze(Brush b)
    {
        b.Freeze();
        return b;
    }

    public void Update(SlideCanvas canvas)
    {
        _canvas = canvas;
        InvalidateVisual();
    }

    protected override void OnRender(DrawingContext dc)
    {
        if (_canvas?.Slide is null) return;
        var zoom = Math.Max(0.05, _canvas.Zoom);
        var thin = 1 / zoom;

        if (ShowGrid && Parent is Canvas host)
        {
            var gridPen = new Pen(new SolidColorBrush(Color.FromArgb(0x30, 0x80, 0x80, 0x80)), thin);
            for (double x = 0; x <= host.Width; x += 24) dc.DrawLine(gridPen, new Point(x, 0), new Point(x, host.Height));
            for (double y = 0; y <= host.Height; y += 24) dc.DrawLine(gridPen, new Point(0, y), new Point(host.Width, y));
            var center = new Pen(new SolidColorBrush(Color.FromArgb(0x60, 0x80, 0x80, 0x80)), thin) { DashStyle = DashStyles.Dash };
            dc.DrawLine(center, new Point(host.Width / 2, 0), new Point(host.Width / 2, host.Height));
            dc.DrawLine(center, new Point(0, host.Height / 2), new Point(host.Width, host.Height / 2));
        }

        var pen = new Pen(Accent, 1.25 / zoom);
        var dashed = new Pen(Accent, thin) { DashStyle = DashStyles.Dash };
        if (!_canvas.IsEditingText)
        {
            foreach (var e in _canvas.Selection)
            {
                if (e is ShapeElement { IsLine: true }) continue;
                var r = _canvas.BoundsOf(e);
                var c = new Point(r.X + r.Width / 2, r.Y + r.Height / 2);
                dc.PushTransform(new RotateTransform(e.Rotation, c.X, c.Y));
                dc.DrawRectangle(null, _canvas.Selection.Count > 1 ? dashed : pen, r);
                dc.Pop();
            }
            if (_canvas.Selection.Count > 1)
                dc.DrawRectangle(null, new Pen(Accent, thin), _canvas.SelectionBounds());

            var size = 8 / zoom;
            var handles = _canvas.Handles();
            var rotate = handles.FirstOrDefault(h => h.Id == 8);
            if (rotate.Id == 8 && _canvas.Primary is { } primary)
            {
                var top = handles.First(h => h.Id == 1).Position;
                dc.DrawLine(new Pen(Accent, thin), top, rotate.Position);
            }
            foreach (var (id, p, _, _) in handles)
            {
                if (id == 8) dc.DrawEllipse(Accent, new Pen(HandleFill, thin), p, size * 0.6, size * 0.6);
                else if (id >= 20) dc.DrawEllipse(HandleFill, new Pen(Accent, 1.5 / zoom), p, size * 0.6, size * 0.6);
                else dc.DrawRectangle(HandleFill, new Pen(Accent, 1.25 / zoom), new Rect(p.X - size / 2, p.Y - size / 2, size, size));
            }
        }
        else if (_canvas.EditingShape is { } editing)
        {
            var r = _canvas.BoundsOf(editing);
            var c = new Point(r.X + r.Width / 2, r.Y + r.Height / 2);
            dc.PushTransform(new RotateTransform(editing.Rotation, c.X, c.Y));
            dc.DrawRectangle(null, dashed, r);
            dc.Pop();
        }

        var guidePen = new Pen(GuideBrush, thin) { DashStyle = DashStyles.Dash };
        foreach (var (a, b) in Guides) dc.DrawLine(guidePen, a, b);
        if (RubberBand is { } band) dc.DrawRectangle(BandFill, new Pen(Accent, thin), band);
        if (InsertPreview is { } preview)
        {
            if (InsertIsLine) dc.DrawLine(new Pen(Accent, 2 / zoom), InsertLine.A, InsertLine.B);
            else dc.DrawRectangle(BandFill, new Pen(Accent, thin), preview);
        }
    }
}
