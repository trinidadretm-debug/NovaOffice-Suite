using System.Security.Cryptography;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Threading;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Engine.IO;
using NovaOffice.Slides.Rendering;
using SlideMedia = NovaOffice.Slides.Engine.MediaElement;
using WpfMedia = System.Windows.Controls.MediaElement;

namespace NovaOffice.Slides.Show;

/// <summary>
/// Escenario de la presentación: dibuja una diapositiva a pantalla completa, reproduce la transición
/// de entrada y las animaciones de cada clic. Lo usan la ventana del público, la vista del moderador
/// y las vistas previas del editor.
/// </summary>
public sealed class SlideStage : Grid
{
    private readonly Viewbox _viewbox = new() { Stretch = Stretch.Uniform };
    private readonly Grid _layers = new() { ClipToBounds = true };
    private readonly Border _blank = new() { Visibility = Visibility.Collapsed };
    private readonly Border _end;
    private readonly DispatcherTimer _finishTimer = new();
    private readonly List<Action> _finishers = new();
    private readonly Queue<int> _pendingGroups = new();
    private Presentation? _presentation;
    private Slide? _slide;
    private Canvas? _current;
    private Dictionary<SlideElement, FrameworkElement> _visuals = new();
    private List<List<List<SlideAnimation>>> _groups = new();
    private bool _transitionRunning;

    public SlideStage(bool playMedia)
    {
        PlayMedia = playMedia;
        Background = Brushes.Black;
        _viewbox.Child = _layers;
        Children.Add(_viewbox);
        Children.Add(_blank);
        _end = new Border
        {
            Background = Brushes.Black,
            Visibility = Visibility.Collapsed,
            Child = new TextBlock
            {
                Text = "Fin de la presentación. Haga clic para salir.",
                Foreground = new SolidColorBrush(Color.FromRgb(0xC8, 0xC8, 0xC8)),
                FontFamily = new FontFamily("Segoe UI"),
                FontSize = 22,
                HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Top,
                Margin = new Thickness(0, 40, 0, 0),
            },
        };
        Children.Add(_end);
        _finishTimer.Tick += (_, _) =>
        {
            FinishAnimations();
            RaiseIdleIfDone();
        };
    }

    public bool PlayMedia { get; }

    /// <summary>Se dispara cuando terminan la transición y las animaciones en curso.</summary>
    public event EventHandler? Idle;

    public bool IsBusy => _transitionRunning || _finishers.Count > 0;

    /// <summary>Muestra una diapositiva con <paramref name="completedGroups"/> grupos de animación ya visibles.</summary>
    public void ShowSlide(Presentation presentation, Slide slide, int completedGroups, bool withTransition)
    {
        FinishAnimations();
        FinishTransition();
        _presentation = presentation;
        _slide = slide;
        _end.Visibility = Visibility.Collapsed;
        _layers.Width = presentation.SlideWidth;
        _layers.Height = presentation.SlideHeight;
        _pendingGroups.Clear();
        if (_current is null && withTransition)
        {
            // Primera diapositiva: la transición parte de una pantalla negra.
            _current = new Canvas { Width = presentation.SlideWidth, Height = presentation.SlideHeight, Background = Brushes.Black };
            _layers.Children.Add(_current);
        }

        _visuals = new Dictionary<SlideElement, FrameworkElement>();
        var canvas = SlideRenderer.Build(slide, presentation, new SlideRenderOptions { Visuals = _visuals, MediaFactory = PlayMedia ? CreatePlayer : null });
        _groups = AnimationXml.Groups(slide);
        for (var g = completedGroups; g < _groups.Count; g++)
            foreach (var sub in _groups[g])
                foreach (var a in sub)
                    if (VisualOf(a) is { } v) v.Opacity = 0;

        var old = _current;
        _current = canvas;
        _layers.Children.Add(canvas);
        if (old is not null && withTransition && slide.Transition.Kind != TransitionKind.None)
            RunTransition(old, canvas, slide.Transition);
        else
        {
            if (old is not null) RemoveLayer(old);
            RaiseIdleIfDone();
        }
    }

    /// <summary>Muestra la diapositiva con un fondo de "transición desde negro" (al empezar la presentación).</summary>
    public void ShowFirst(Presentation presentation, Slide slide, int completedGroups)
    {
        _current ??= new Canvas { Width = presentation.SlideWidth, Height = presentation.SlideHeight, Background = Brushes.Black };
        if (!_layers.Children.Contains(_current)) _layers.Children.Add(_current);
        ShowSlide(presentation, slide, completedGroups, withTransition: true);
    }

    public void ShowEnd()
    {
        FinishAnimations();
        FinishTransition();
        StopMedia();
        _end.Visibility = Visibility.Visible;
    }

    public void SetBlank(Color? color)
    {
        _blank.Visibility = color is null ? Visibility.Collapsed : Visibility.Visible;
        if (color is { } c) _blank.Background = new SolidColorBrush(c);
    }

    private FrameworkElement? VisualOf(SlideAnimation a) =>
        _visuals.FirstOrDefault(kv => kv.Key.Id == a.ElementId).Value;

    // ─────────────────────────────── Animaciones ───────────────────────────────

    /// <summary>Reproduce un grupo de animación (lo que ocurre con un clic). Si hay una transición en curso, espera.</summary>
    public void PlayGroup(int index)
    {
        if (index < 0 || index >= _groups.Count) return;
        if (_transitionRunning)
        {
            _pendingGroups.Enqueue(index);
            return;
        }
        FinishAnimations();
        double start = 0;
        double total = 0;
        foreach (var sub in _groups[index])
        {
            var subLength = 0.0;
            foreach (var a in sub)
            {
                if (VisualOf(a) is not { } v) continue;
                Animate(v, a, start + a.DelayMs);
                subLength = Math.Max(subLength, a.DelayMs + a.DurationMs);
            }
            start += subLength;
            total = start;
        }
        _finishTimer.Interval = TimeSpan.FromMilliseconds(total + 40);
        _finishTimer.Start();
    }

    private void Animate(FrameworkElement v, SlideAnimation a, double beginMs)
    {
        var begin = TimeSpan.FromMilliseconds(beginMs);
        var duration = new Duration(TimeSpan.FromMilliseconds(Math.Max(1, a.DurationMs)));
        var ease = new CubicEase { EasingMode = EasingMode.EaseOut };
        var group = EnsureTransformGroup(v);
        Transform? added = null;

        switch (a.Effect)
        {
            case AnimationEffect.Appear:
                v.BeginAnimation(OpacityProperty, new DoubleAnimation(0, 1, new Duration(TimeSpan.FromMilliseconds(1))) { BeginTime = begin, FillBehavior = FillBehavior.HoldEnd });
                break;
            case AnimationEffect.Fade:
                v.BeginAnimation(OpacityProperty, new DoubleAnimation(0, 1, duration) { BeginTime = begin });
                break;
            case AnimationEffect.FlyIn:
            {
                var translate = new TranslateTransform();
                group.Children.Insert(0, translate);
                added = translate;
                var distance = (_presentation?.SlideHeight ?? 540) - Canvas.GetTop(v) + 10;
                v.BeginAnimation(OpacityProperty, new DoubleAnimation(0, 1, new Duration(TimeSpan.FromMilliseconds(1))) { BeginTime = begin });
                translate.BeginAnimation(TranslateTransform.YProperty, new DoubleAnimation(distance, 0, duration) { BeginTime = begin, EasingFunction = ease });
                break;
            }
            case AnimationEffect.Wipe:
            {
                var stopA = new GradientStop(Colors.Transparent, 1);
                var stopB = new GradientStop(Colors.Black, 1);
                v.OpacityMask = new LinearGradientBrush(new GradientStopCollection { new(Colors.Transparent, 0), stopA, stopB, new(Colors.Black, 1) }, new Point(0, 0), new Point(0, 1));
                v.BeginAnimation(OpacityProperty, new DoubleAnimation(0, 1, new Duration(TimeSpan.FromMilliseconds(1))) { BeginTime = begin });
                var wipe = new DoubleAnimation(1, 0, duration) { BeginTime = begin };
                stopA.BeginAnimation(GradientStop.OffsetProperty, wipe);
                stopB.BeginAnimation(GradientStop.OffsetProperty, wipe);
                break;
            }
            case AnimationEffect.Zoom:
            {
                var scale = new ScaleTransform(0, 0);
                group.Children.Insert(0, scale);
                added = scale;
                v.RenderTransformOrigin = new Point(0.5, 0.5);
                v.BeginAnimation(OpacityProperty, new DoubleAnimation(0, 1, duration) { BeginTime = begin });
                var grow = new DoubleAnimation(0, 1, duration) { BeginTime = begin, EasingFunction = ease };
                scale.BeginAnimation(ScaleTransform.ScaleXProperty, grow);
                scale.BeginAnimation(ScaleTransform.ScaleYProperty, grow);
                break;
            }
        }

        _finishers.Add(() =>
        {
            v.BeginAnimation(OpacityProperty, null);
            v.Opacity = 1;
            v.OpacityMask = null;
            if (added is not null) group.Children.Remove(added);
        });
    }

    private static TransformGroup EnsureTransformGroup(FrameworkElement v)
    {
        if (v.RenderTransform is TransformGroup g && !g.IsFrozen) return g;
        var group = new TransformGroup();
        if (v.RenderTransform is { } existing && existing != Transform.Identity) group.Children.Add(existing.CloneCurrentValue());
        v.RenderTransform = group;
        return group;
    }

    /// <summary>Termina al instante las animaciones en curso (un clic durante una animación la completa).</summary>
    public void FinishAnimations()
    {
        _finishTimer.Stop();
        if (_finishers.Count == 0) return;
        foreach (var f in _finishers.ToList()) f();
        _finishers.Clear();
    }

    // ─────────────────────────────── Transiciones ───────────────────────────────

    private Action? _transitionFinisher;

    private void RunTransition(Canvas old, Canvas next, SlideTransition t)
    {
        _transitionRunning = true;
        var w = _presentation!.SlideWidth;
        var h = _presentation.SlideHeight;
        var duration = new Duration(TimeSpan.FromMilliseconds(Math.Max(100, t.DurationMs)));
        var ease = new CubicEase { EasingMode = EasingMode.EaseInOut };
        AnimationTimeline? driver = null;

        (double X, double Y) Dir() => t.Direction switch
        {
            TransitionDirection.Right => (-w, 0),
            TransitionDirection.Up => (0, h),
            TransitionDirection.Down => (0, -h),
            _ => (w, 0),
        };

        switch (t.Kind)
        {
            case TransitionKind.Fade:
                driver = new DoubleAnimation(0, 1, duration);
                next.BeginAnimation(OpacityProperty, driver);
                break;
            case TransitionKind.Push:
            {
                var (dx, dy) = Dir();
                var tn = new TranslateTransform(dx, dy);
                var to = new TranslateTransform();
                next.RenderTransform = tn;
                old.RenderTransform = to;
                driver = new DoubleAnimation(1, 0, duration) { EasingFunction = ease };
                tn.BeginAnimation(TranslateTransform.XProperty, new DoubleAnimation(dx, 0, duration) { EasingFunction = ease });
                tn.BeginAnimation(TranslateTransform.YProperty, new DoubleAnimation(dy, 0, duration) { EasingFunction = ease });
                to.BeginAnimation(TranslateTransform.XProperty, new DoubleAnimation(0, -dx, duration) { EasingFunction = ease });
                to.BeginAnimation(TranslateTransform.YProperty, new DoubleAnimation(0, -dy, duration) { EasingFunction = ease });
                break;
            }
            case TransitionKind.Cover:
            {
                var (dx, dy) = Dir();
                var tn = new TranslateTransform(dx, dy);
                next.RenderTransform = tn;
                driver = new DoubleAnimation(dx, 0, duration) { EasingFunction = ease };
                tn.BeginAnimation(TranslateTransform.XProperty, driver);
                tn.BeginAnimation(TranslateTransform.YProperty, new DoubleAnimation(dy, 0, duration) { EasingFunction = ease });
                break;
            }
            case TransitionKind.Wipe:
            {
                var (dx, dy) = Dir();
                var horizontal = Math.Abs(dx) > 0;
                var fromEnd = dx > 0 || dy > 0;
                var stopA = new GradientStop(Colors.Black, fromEnd ? 1 : 0);
                var stopB = new GradientStop(Colors.Transparent, fromEnd ? 1 : 0);
                var start = horizontal ? new Point(fromEnd ? 1 : 0, 0) : new Point(0, fromEnd ? 1 : 0);
                var end = horizontal ? new Point(fromEnd ? 0 : 1, 0) : new Point(0, fromEnd ? 0 : 1);
                next.OpacityMask = new LinearGradientBrush(new GradientStopCollection { new(Colors.Black, 0), stopA, stopB, new(Colors.Transparent, 1) }, start, end);
                driver = new DoubleAnimation(0, 1, duration) { EasingFunction = ease };
                stopA.BeginAnimation(GradientStop.OffsetProperty, driver);
                stopB.BeginAnimation(GradientStop.OffsetProperty, new DoubleAnimation(0.02, 1, duration) { EasingFunction = ease });
                break;
            }
            case TransitionKind.Split:
            {
                var vertical = t.Direction is TransitionDirection.Left or TransitionDirection.Right;
                var clip = new RectangleGeometry(vertical ? new Rect(w / 2, 0, 0, h) : new Rect(0, h / 2, w, 0));
                next.Clip = clip;
                driver = new RectAnimation(clip.Rect, new Rect(0, 0, w, h), duration) { EasingFunction = ease };
                clip.BeginAnimation(RectangleGeometry.RectProperty, driver);
                break;
            }
            case TransitionKind.Zoom:
            {
                var scale = new ScaleTransform(0.3, 0.3, w / 2, h / 2);
                next.RenderTransform = scale;
                driver = new DoubleAnimation(0.3, 1, duration) { EasingFunction = ease };
                scale.BeginAnimation(ScaleTransform.ScaleXProperty, driver);
                scale.BeginAnimation(ScaleTransform.ScaleYProperty, new DoubleAnimation(0.3, 1, duration) { EasingFunction = ease });
                next.BeginAnimation(OpacityProperty, new DoubleAnimation(0, 1, duration));
                break;
            }
        }

        _transitionFinisher = () =>
        {
            next.BeginAnimation(OpacityProperty, null);
            next.Opacity = 1;
            next.RenderTransform = Transform.Identity;
            next.OpacityMask = null;
            next.Clip = null;
            RemoveLayer(old);
        };
        var timer = new DispatcherTimer { Interval = duration.TimeSpan + TimeSpan.FromMilliseconds(30) };
        timer.Tick += (_, _) =>
        {
            timer.Stop();
            if (_transitionRunning) FinishTransition();
        };
        timer.Start();
    }

    /// <summary>Completa al instante la transición en curso y reproduce los grupos que esperaban.</summary>
    public void FinishTransition()
    {
        if (!_transitionRunning) return;
        _transitionRunning = false;
        _transitionFinisher?.Invoke();
        _transitionFinisher = null;
        while (_pendingGroups.Count > 0)
        {
            PlayGroup(_pendingGroups.Dequeue());
            if (_pendingGroups.Count > 0) FinishAnimations();
        }
        RaiseIdleIfDone();
    }

    private void RemoveLayer(Canvas layer)
    {
        StopMedia(layer);
        _layers.Children.Remove(layer);
    }

    private void RaiseIdleIfDone()
    {
        if (!IsBusy) Idle?.Invoke(this, EventArgs.Empty);
    }

    // ─────────────────────────────── Video y audio ───────────────────────────────

    private static readonly string MediaFolder = Path.Combine(Path.GetTempPath(), "NovaOffice", "media");

    private FrameworkElement CreatePlayer(SlideMedia media)
    {
        var grid = new Grid { Background = Brushes.Black, Cursor = Cursors.Hand };
        var poster = SlideRenderer.MediaVisual(media);
        WpfMedia? player = null;
        try
        {
            Directory.CreateDirectory(MediaFolder);
            var hash = Convert.ToHexString(SHA1.HashData(media.Data))[..16];
            var file = Path.Combine(MediaFolder, hash + media.Extension);
            if (!File.Exists(file)) File.WriteAllBytes(file, media.Data);
            player = new WpfMedia { Source = new Uri(file), LoadedBehavior = MediaState.Manual, UnloadedBehavior = MediaState.Close, Stretch = Stretch.Uniform, Volume = 1 };
            grid.Children.Add(player);
        }
        catch (IOException)
        {
            // Sin acceso a la carpeta temporal: se muestra la portada y no se reproduce.
        }
        grid.Children.Add(poster);
        var playing = false;
        grid.MouseLeftButtonDown += (_, e) =>
        {
            e.Handled = true; // un clic en el video no avanza la presentación
            if (player is null) return;
            if (playing) player.Pause();
            else
            {
                poster.Visibility = media.Kind == MediaKind.Video ? Visibility.Collapsed : Visibility.Visible;
                player.Play();
            }
            playing = !playing;
        };
        if (player is not null) player.MediaEnded += (_, _) => { playing = false; player.Stop(); poster.Visibility = Visibility.Visible; };
        grid.Tag = player;
        return grid;
    }

    private void StopMedia(Canvas? layer = null)
    {
        var target = layer ?? _current;
        if (target is null) return;
        foreach (var player in FindPlayers(target)) player.Close();
    }

    private static IEnumerable<WpfMedia> FindPlayers(DependencyObject root)
    {
        var count = VisualTreeHelper.GetChildrenCount(root);
        for (var i = 0; i < count; i++)
        {
            var child = VisualTreeHelper.GetChild(root, i);
            if (child is WpfMedia m) yield return m;
            foreach (var inner in FindPlayers(child)) yield return inner;
        }
    }

    public static void CleanupMedia()
    {
        try
        {
            if (Directory.Exists(MediaFolder)) Directory.Delete(MediaFolder, true);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // Un reproductor aún tiene el archivo abierto: se borrará en la próxima presentación.
        }
    }
}
