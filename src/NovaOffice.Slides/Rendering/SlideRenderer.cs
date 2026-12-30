using System.Globalization;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;
using NovaOffice.Calc.Views;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Engine.IO;
using MediaElement = NovaOffice.Slides.Engine.MediaElement;
using Path = System.Windows.Shapes.Path;

namespace NovaOffice.Slides.Rendering;

/// <summary>Opciones de dibujo de una diapositiva.</summary>
public sealed class SlideRenderOptions
{
    /// <summary>Editor: muestra los textos de ayuda y el contorno de los marcadores vacíos.</summary>
    public bool ShowPrompts { get; init; }
    /// <summary>Se rellena con el control que dibuja cada elemento (animaciones, selección).</summary>
    public Dictionary<SlideElement, FrameworkElement>? Visuals { get; init; }
    /// <summary>Presentación: sustituye la portada de video/audio por un reproductor.</summary>
    public Func<MediaElement, FrameworkElement?>? MediaFactory { get; init; }
    /// <summary>Elemento que no se dibuja (el que se está editando como texto).</summary>
    public SlideElement? Skip { get; init; }
}

/// <summary>
/// Dibuja una diapositiva como árbol de controles WPF en unidades de punto (960 × 540 para 16:9).
/// Lo usan el editor, las miniaturas, la presentación, la vista del moderador, la impresión y PNG.
/// </summary>
public static class SlideRenderer
{
    private static readonly Dictionary<string, SolidColorBrush> BrushCache = new();
    private static readonly Dictionary<string, FontFamily> FontCache = new();
    private static readonly ConditionalWeakTable<byte[], ImageHolder> ImageCache = new();

    private sealed class ImageHolder
    {
        public ImageSource? Image { get; init; }
    }

    public static SolidColorBrush Brush(string hex)
    {
        lock (BrushCache)
        {
            if (BrushCache.TryGetValue(hex, out var b)) return b;
            Color c;
            try { c = (Color)ColorConverter.ConvertFromString(hex); }
            catch (FormatException) { c = Colors.Black; }
            b = new SolidColorBrush(c);
            b.Freeze();
            BrushCache[hex] = b;
            return b;
        }
    }

    public static Brush Brush(SlideTheme theme, string? color, string fallback = "#000000") => Brush(theme.Resolve(color, fallback));

    public static FontFamily Font(string name)
    {
        lock (FontCache)
        {
            if (!FontCache.TryGetValue(name, out var f)) FontCache[name] = f = new FontFamily(name + ", Segoe UI");
            return f;
        }
    }

    public static ImageSource? Image(byte[] data)
    {
        if (data.Length == 0) return null;
        return ImageCache.GetValue(data, d => new ImageHolder { Image = NovaOffice.UI.Imaging.ImageLoader.TryLoad(d) }).Image;
    }

    public static Brush BackgroundBrush(Slide slide, SlideTheme theme)
    {
        if (slide.Background is not null) return Brush(theme, slide.Background, theme.Background);
        if (theme.BackgroundTo is { } to)
        {
            var g = new LinearGradientBrush(((SolidColorBrush)Brush(theme.Background)).Color, ((SolidColorBrush)Brush(to)).Color, 90);
            g.Freeze();
            return g;
        }
        return Brush(theme.Background);
    }

    public static Canvas Build(Slide slide, Presentation presentation, SlideRenderOptions? options = null)
    {
        options ??= new SlideRenderOptions();
        var theme = presentation.Theme;
        var canvas = new Canvas
        {
            Width = presentation.SlideWidth,
            Height = presentation.SlideHeight,
            Background = BackgroundBrush(slide, theme),
            ClipToBounds = true,
            SnapsToDevicePixels = false,
        };
        TextOptions.SetTextFormattingMode(canvas, TextFormattingMode.Ideal);
        // Los elementos del patrón no se registran en Visuals: no se editan ni se animan en la diapositiva.
        foreach (var fixedElement in PptxWriter.BackgroundElements(slide, presentation))
            canvas.Children.Add(ElementVisual(fixedElement, theme, new SlideRenderOptions()));
        foreach (var element in slide.Elements)
        {
            if (ReferenceEquals(element, options.Skip)) continue;
            canvas.Children.Add(ElementVisual(element, theme, options));
        }
        return canvas;
    }

    public static FrameworkElement ElementVisual(SlideElement element, SlideTheme theme, SlideRenderOptions options)
    {
        FrameworkElement content = element switch
        {
            ShapeElement s => ShapeVisual(s, theme, options),
            PictureElement p => PictureVisual(p),
            TableElement t => TableVisual(t, theme),
            ChartElement c => ChartVisual(c),
            MediaElement m => options.MediaFactory?.Invoke(m) ?? MediaVisual(m),
            GroupElement g => GroupVisual(g, theme, options),
            _ => new Border(),
        };
        content.Width = Math.Max(1, element.Width);
        content.Height = Math.Max(element is ShapeElement { IsLine: true } ? 0.5 : 1, element.Height);
        Canvas.SetLeft(content, element.X);
        Canvas.SetTop(content, element.Y);
        var transforms = new TransformGroup();
        if (element.FlipH || element.FlipV) transforms.Children.Add(new ScaleTransform(element.FlipH ? -1 : 1, element.FlipV ? -1 : 1));
        if (Math.Abs(element.Rotation) > 0.01) transforms.Children.Add(new RotateTransform(element.Rotation));
        if (transforms.Children.Count > 0 && element is not ShapeElement { IsLine: true })
        {
            content.RenderTransformOrigin = new Point(0.5, 0.5);
            content.RenderTransform = transforms;
        }
        else if (element is ShapeElement { IsLine: true } && (element.FlipH || element.FlipV))
        {
            content.RenderTransformOrigin = new Point(0.5, 0.5);
            content.RenderTransform = new ScaleTransform(element.FlipH ? -1 : 1, element.FlipV ? -1 : 1);
        }
        content.IsHitTestVisible = element is MediaElement && options.MediaFactory is not null;
        options.Visuals?.TryAdd(element, content);
        return content;
    }

    // ─────────────────────────────── Formas y texto ───────────────────────────────

    private static FrameworkElement ShapeVisual(ShapeElement s, SlideTheme theme, SlideRenderOptions options)
    {
        var grid = new Grid { ClipToBounds = false };
        var w = Math.Max(1, s.Width);
        var h = Math.Max(s.IsLine ? 0 : 1, s.Height);
        if (s.Fill is not null || s.LineColor is not null)
        {
            var path = new Path
            {
                Data = ShapeGeometries.Build(s.Geometry, w, h),
                Fill = s.Fill is null || s.IsLine ? null : Brush(theme, s.Fill),
                Stroke = s.LineColor is null ? null : Brush(theme, s.LineColor),
                StrokeThickness = s.LineColor is null ? 0 : s.LineWidth,
                StrokeLineJoin = PenLineJoin.Round,
                StrokeStartLineCap = PenLineCap.Round,
                StrokeEndLineCap = PenLineCap.Round,
                Stretch = Stretch.None,
                HorizontalAlignment = HorizontalAlignment.Left,
                VerticalAlignment = VerticalAlignment.Top,
            };
            grid.Children.Add(path);
            if (s.Geometry == ShapeGeometry.Arrow && s.LineColor is not null)
                grid.Children.Add(new Path { Data = ShapeGeometries.ArrowHead(w, h, s.LineWidth), Fill = Brush(theme, s.LineColor), Stretch = Stretch.None, HorizontalAlignment = HorizontalAlignment.Left, VerticalAlignment = VerticalAlignment.Top });
        }
        if (s.IsLine) return grid;

        var empty = s.Text.IsEmpty;
        if (options.ShowPrompts && s.IsPlaceholder && empty)
            grid.Children.Add(new Rectangle { Stroke = new SolidColorBrush(Color.FromArgb(0x90, 0x80, 0x80, 0x80)), StrokeThickness = 1, StrokeDashArray = new DoubleCollection { 4, 3 } });
        var prompt = options.ShowPrompts && s.IsPlaceholder && empty ? SlideFactory.Prompt(s.Role) : null;
        var defaultColor = s.Fill is not null && !s.IsPlaceholder ? "lt1" : "tx1";
        grid.Children.Add(TextVisual(s.Text, s.Role, theme, defaultColor, prompt));
        return grid;
    }

    /// <summary>Texto con formato dentro de una caja (márgenes internos y anclaje vertical).</summary>
    public static FrameworkElement TextVisual(TextBody body, PlaceholderRole role, SlideTheme theme, string defaultColor, string? prompt = null, bool forceBold = false)
    {
        var panel = new StackPanel
        {
            Margin = new Thickness(body.InsetLeft, body.InsetTop, body.InsetRight, body.InsetBottom),
            VerticalAlignment = body.Anchor switch { VerticalAnchor.Middle => VerticalAlignment.Center, VerticalAnchor.Bottom => VerticalAlignment.Bottom, _ => VerticalAlignment.Top },
        };
        var heading = TextDefaults.IsHeading(role);
        var paragraphs = body.Paragraphs.Count > 0 ? body.Paragraphs : new List<TextParagraph> { new() };
        var counters = new int[10];
        for (var i = 0; i < paragraphs.Count; i++)
        {
            var p = paragraphs[i];
            var level = Math.Clamp(p.Level, 0, 9);
            if (p.Bullet == BulletKind.Number) counters[level]++;
            else counters[level] = 0;
            for (var l = level + 1; l < counters.Length; l++) counters[l] = 0;

            var defaultSize = TextDefaults.Size(role, p.Level);
            var firstRun = p.Runs.FirstOrDefault(r => r.Text.Length > 0) ?? p.Runs.FirstOrDefault() ?? new TextRun();
            var size = firstRun.Size ?? defaultSize;
            var block = new TextBlock
            {
                TextAlignment = p.Align switch { TextAlign.Center => TextAlignment.Center, TextAlign.Right => TextAlignment.Right, TextAlign.Justify => TextAlignment.Justify, _ => TextAlignment.Left },
                TextWrapping = body.Wrap ? TextWrapping.Wrap : TextWrapping.NoWrap,
                FontSize = Math.Max(1, size),
                FontFamily = Font(firstRun.Font ?? (heading ? theme.MajorFont : theme.MinorFont)),
                Foreground = Brush(theme, firstRun.Color ?? defaultColor),
            };
            if (Math.Abs(p.LineSpacing - 1) > 0.01 || heading)
            {
                block.LineStackingStrategy = LineStackingStrategy.BlockLineHeight;
                block.LineHeight = Math.Max(1, size * 1.2 * p.LineSpacing * (heading ? 0.9 : 1));
            }
            var hasText = p.Runs.Any(r => r.Text.Length > 0);
            if (!hasText && prompt is not null && i == 0)
            {
                block.Inlines.Add(new Run(prompt));
                block.Opacity = 0.55;
                if (forceBold || firstRun.Bold) (block.FontWeight, block.FontFamily) = (FontWeights.Bold, Font(BoldFamily(firstRun.Font ?? (heading ? theme.MajorFont : theme.MinorFont))));
            }
            foreach (var run in p.Runs) AddRun(block, run, role, p.Level, theme, defaultColor, heading, forceBold);

            FrameworkElement line = block;
            var indent = 22.5;
            if (p.Bullet != BulletKind.None && hasText)
            {
                var marker = new TextBlock
                {
                    Text = p.Bullet == BulletKind.Number ? counters[level].ToString(CultureInfo.InvariantCulture) + "." : "•",
                    FontSize = block.FontSize,
                    FontFamily = block.FontFamily,
                    Foreground = block.Foreground,
                    Width = indent,
                    LineStackingStrategy = block.LineStackingStrategy,
                    LineHeight = block.LineHeight,
                };
                var dock = new DockPanel { LastChildFill = true };
                DockPanel.SetDock(marker, Dock.Left);
                dock.Children.Add(marker);
                dock.Children.Add(block);
                line = dock;
                line.Margin = new Thickness(level * indent, i == 0 ? 0 : p.SpaceBefore + Math.Max(0, size * 0.2), 0, 0);
            }
            else line.Margin = new Thickness(level * indent, i == 0 ? 0 : p.SpaceBefore + (role == PlaceholderRole.Body ? size * 0.2 : 0), 0, 0);
            panel.Children.Add(line);
        }
        return panel;
    }

    /// <summary>«Calibri Light» no tiene negrita: WPF la dibujaría fina. Como PowerPoint, se usa la de «Calibri».</summary>
    private static string BoldFamily(string family) => family.EndsWith(" Light", StringComparison.OrdinalIgnoreCase) ? family[..^6] : family;

    private static void AddRun(TextBlock block, TextRun run, PlaceholderRole role, int level, SlideTheme theme, string defaultColor, bool heading, bool forceBold)
    {
        var pieces = run.Text.Split('\v');
        for (var i = 0; i < pieces.Length; i++)
        {
            if (i > 0) block.Inlines.Add(new LineBreak());
            if (pieces[i].Length == 0) continue;
            var bold = run.Bold || forceBold;
            var family = run.Font ?? (heading ? theme.MajorFont : theme.MinorFont);
            var r = new Run(pieces[i])
            {
                FontSize = Math.Max(1, run.Size ?? TextDefaults.Size(role, level)),
                FontFamily = Font(bold ? BoldFamily(family) : family),
                Foreground = Brush(theme, run.Color ?? defaultColor),
                FontWeight = bold ? FontWeights.Bold : FontWeights.Normal,
                FontStyle = run.Italic ? FontStyles.Italic : FontStyles.Normal,
            };
            if (run.Underline || run.Strike)
            {
                var decorations = new TextDecorationCollection();
                if (run.Underline) decorations.Add(TextDecorations.Underline);
                if (run.Strike) decorations.Add(TextDecorations.Strikethrough);
                r.TextDecorations = decorations;
            }
            block.Inlines.Add(r);
        }
    }

    // ─────────────────────────────── Imágenes, tablas, gráficos, multimedia ───────────────────────────────

    private static FrameworkElement PictureVisual(PictureElement p)
    {
        var source = Image(p.Data);
        if (source is not null) return new Image { Source = source, Stretch = Stretch.Fill };
        return new Border
        {
            Background = new SolidColorBrush(Color.FromRgb(0xEE, 0xEE, 0xEE)),
            BorderBrush = Brushes.Gray,
            BorderThickness = new Thickness(1),
            Child = new TextBlock { Text = "Imagen no compatible", HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center, Foreground = Brushes.Gray, FontSize = 12 },
        };
    }

    private static FrameworkElement TableVisual(TableElement t, SlideTheme theme)
    {
        var grid = new Grid();
        var totalW = Math.Max(1, t.ColumnWidths.Sum());
        var totalH = Math.Max(1, t.RowHeights.Sum());
        foreach (var w in t.ColumnWidths) grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(w / totalW, GridUnitType.Star) });
        foreach (var h in t.RowHeights) grid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(h / totalH, GridUnitType.Star) });
        var border = Brush(theme, theme.IsDark ? "bg2" : "bg1");
        for (var r = 0; r < t.RowCount; r++)
        for (var c = 0; c < t.ColumnCount; c++)
        {
            var cell = t.Rows[r][c];
            var header = t.HeaderRow && r == 0;
            var visual = new Border
            {
                Background = Brush(theme, TableStyle.CellFill(t, theme, r, c)),
                BorderBrush = border,
                BorderThickness = new Thickness(0.5),
                ClipToBounds = true,
                Child = TextVisual(WithInsets(cell.Text), PlaceholderRole.None, theme, TableStyle.CellTextColor(t, r), forceBold: header),
            };
            Grid.SetRow(visual, r);
            Grid.SetColumn(visual, c);
            grid.Children.Add(visual);
        }
        return grid;
    }

    private static TextBody WithInsets(TextBody body)
    {
        var copy = body.Clone();
        copy.InsetLeft = copy.InsetRight = 7.2;
        copy.InsetTop = copy.InsetBottom = 3.6;
        return copy;
    }

    private static FrameworkElement ChartVisual(ChartElement c)
    {
        var (_, sheet, model) = c.ToWorksheet();
        return new ChartView { Model = model, Sheet = sheet };
    }

    public static FrameworkElement MediaVisual(MediaElement m)
    {
        var grid = new Grid { Background = new SolidColorBrush(Color.FromRgb(0x20, 0x20, 0x24)) };
        if (Image(m.Poster) is { } poster) grid.Children.Add(new Image { Source = poster, Stretch = Stretch.UniformToFill });
        var size = Math.Max(16, Math.Min(m.Width, m.Height) * 0.35);
        grid.Children.Add(new Border
        {
            Width = size, Height = size, CornerRadius = new CornerRadius(size / 2),
            Background = new SolidColorBrush(Color.FromArgb(0xB0, 0, 0, 0)),
            HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center,
            Child = new TextBlock
            {
                Text = m.Kind == MediaKind.Video ? "" : "",
                FontFamily = new FontFamily("Segoe Fluent Icons, Segoe MDL2 Assets"),
                FontSize = size * 0.45, Foreground = Brushes.White,
                HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(m.Kind == MediaKind.Video ? size * 0.06 : 0, 0, 0, 0),
            },
        });
        return grid;
    }

    private static FrameworkElement GroupVisual(GroupElement g, SlideTheme theme, SlideRenderOptions options)
    {
        var canvas = new Canvas { ClipToBounds = false };
        foreach (var child in g.Children)
        {
            var visual = ElementVisual(child, theme, options);
            Canvas.SetLeft(visual, child.X - g.X);
            Canvas.SetTop(visual, child.Y - g.Y);
            canvas.Children.Add(visual);
        }
        return canvas;
    }
}
