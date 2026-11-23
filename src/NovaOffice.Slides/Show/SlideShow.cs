using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Engine.IO;
using NovaOffice.Slides.Rendering;
using NovaOffice.UI.Dialogs;

namespace NovaOffice.Slides.Show;

/// <summary>Estado de la presentación (diapositiva y grupo de animación) compartido por todas las ventanas.</summary>
public sealed class SlideShowController
{
    private readonly List<int> _order;
    private string _typedNumber = "";

    public SlideShowController(Presentation presentation, int startSlide)
    {
        Presentation = presentation;
        _order = Enumerable.Range(0, presentation.Slides.Count).Where(i => !presentation.Slides[i].Hidden).ToList();
        if (_order.Count == 0) _order = Enumerable.Range(0, presentation.Slides.Count).ToList();
        Position = Math.Max(0, _order.FindIndex(i => i >= startSlide));
        Stopwatch.Start();
    }

    public Presentation Presentation { get; }
    public int Position { get; private set; }
    public int Step { get; private set; }
    public bool Ended { get; private set; }
    public Color? Blank { get; private set; }
    public Stopwatch Stopwatch { get; } = new();
    public int SlideIndex => _order[Position];
    public Slide Slide => Presentation.Slides[SlideIndex];
    public Slide? NextSlide => Position + 1 < _order.Count ? Presentation.Slides[_order[Position + 1]] : null;
    public int VisibleCount => _order.Count;
    public int Groups => AnimationXml.Groups(Slide).Count;

    /// <summary>Diapositiva mostrada (con o sin transición) y grupos ya visibles.</summary>
    public event Action<bool>? SlideShown;
    public event Action<int>? GroupPlayed;
    public event Action? BlankChanged;
    public event Action? EndReached;
    public event Action? ExitRequested;

    public void Begin()
    {
        Step = 0;
        SlideShown?.Invoke(true);
        AutoStart();
    }

    private bool FirstGroupIsAutomatic()
    {
        var groups = AnimationXml.Groups(Slide);
        return groups.Count > 0 && groups[0][0][0].Trigger != AnimationTrigger.OnClick;
    }

    private void AutoStart()
    {
        if (Step == 0 && FirstGroupIsAutomatic()) PlayNextGroup();
    }

    private void PlayNextGroup()
    {
        var index = Step;
        Step++;
        GroupPlayed?.Invoke(index);
    }

    public void Next()
    {
        if (Blank is not null)
        {
            SetBlank(null);
            return;
        }
        if (Ended)
        {
            ExitRequested?.Invoke();
            return;
        }
        if (Step < Groups)
        {
            PlayNextGroup();
            return;
        }
        if (Position + 1 < _order.Count)
        {
            Position++;
            Step = 0;
            SlideShown?.Invoke(true);
            AutoStart();
            return;
        }
        Ended = true;
        EndReached?.Invoke();
    }

    public void Previous()
    {
        if (Blank is not null) SetBlank(null);
        if (Ended)
        {
            Ended = false;
            Step = Groups;
            SlideShown?.Invoke(false);
            return;
        }
        if (Position == 0)
        {
            Step = Groups;
            SlideShown?.Invoke(false);
            return;
        }
        Position--;
        Step = Groups;
        SlideShown?.Invoke(false);
    }

    public void GoToSlide(int slideIndex)
    {
        var pos = _order.IndexOf(slideIndex);
        if (pos < 0)
        {
            // Diapositiva oculta: se puede mostrar si se pide expresamente.
            _order.Add(slideIndex);
            _order.Sort();
            pos = _order.IndexOf(slideIndex);
        }
        Ended = false;
        Position = pos;
        Step = 0;
        SetBlank(null);
        SlideShown?.Invoke(true);
        AutoStart();
    }

    public void SetBlank(Color? color)
    {
        if (Blank == color) return;
        Blank = color;
        BlankChanged?.Invoke();
    }

    public void Exit() => ExitRequested?.Invoke();

    /// <summary>Teclas comunes a la ventana del público y a la del moderador.</summary>
    public bool HandleKey(Key key)
    {
        if (key is >= Key.D0 and <= Key.D9 or >= Key.NumPad0 and <= Key.NumPad9)
        {
            _typedNumber += key >= Key.NumPad0 ? (char)('0' + (key - Key.NumPad0)) : (char)('0' + (key - Key.D0));
            return true;
        }
        if (key == Key.Enter && _typedNumber.Length > 0)
        {
            if (int.TryParse(_typedNumber, out var n) && n >= 1 && n <= Presentation.Slides.Count) GoToSlide(n - 1);
            _typedNumber = "";
            return true;
        }
        _typedNumber = "";
        switch (key)
        {
            case Key.Right or Key.Down or Key.Space or Key.Enter or Key.PageDown or Key.N:
                Next();
                return true;
            case Key.Left or Key.Up or Key.Back or Key.PageUp or Key.P:
                Previous();
                return true;
            case Key.Home:
                GoToSlide(_order[0]);
                return true;
            case Key.End:
                GoToSlide(_order[^1]);
                return true;
            case Key.B or Key.OemPeriod:
                SetBlank(Blank == Colors.Black ? null : Colors.Black);
                return true;
            case Key.W or Key.OemComma:
                SetBlank(Blank == Colors.White ? null : Colors.White);
                return true;
            case Key.Escape or Key.OemMinus or Key.Subtract:
                Exit();
                return true;
        }
        return false;
    }

    public ContextMenu BuildMenu()
    {
        var menu = new ContextMenu();
        MenuItem Item(string header, Action action)
        {
            var item = new MenuItem { Header = header };
            item.Click += (_, _) => action();
            menu.Items.Add(item);
            return item;
        }
        Item("Siguiente", Next);
        Item("Anterior", Previous);
        var go = new MenuItem { Header = "Ir a la diapositiva" };
        for (var i = 0; i < Presentation.Slides.Count; i++)
        {
            var index = i;
            var title = Presentation.Slides[i].TitleText;
            var item = new MenuItem { Header = $"{i + 1}. {(title.Length > 40 ? title[..40] + "…" : title)}{(Presentation.Slides[i].Hidden ? " (oculta)" : "")}", IsChecked = i == SlideIndex };
            item.Click += (_, _) => GoToSlide(index);
            go.Items.Add(item);
        }
        menu.Items.Add(go);
        menu.Items.Add(new Separator());
        Item(Blank == Colors.Black ? "Quitar pantalla negra" : "Pantalla negra (B)", () => SetBlank(Blank == Colors.Black ? null : Colors.Black));
        Item(Blank == Colors.White ? "Quitar pantalla blanca" : "Pantalla blanca (W)", () => SetBlank(Blank == Colors.White ? null : Colors.White));
        menu.Items.Add(new Separator());
        Item("Finalizar presentación (Esc)", Exit);
        return menu;
    }
}

/// <summary>Une un escenario a los eventos del controlador.</summary>
internal static class StageBinding
{
    public static void Bind(SlideStage stage, SlideShowController controller)
    {
        controller.SlideShown += transition => stage.ShowSlide(controller.Presentation, controller.Slide, controller.Step, transition);
        controller.GroupPlayed += index => stage.PlayGroup(index);
        controller.BlankChanged += () => stage.SetBlank(controller.Blank);
        controller.EndReached += stage.ShowEnd;
    }
}

/// <summary>Ventana del público: la presentación a pantalla completa.</summary>
public sealed class SlideShowWindow : Window
{
    private readonly SlideShowController _controller;
    private readonly DispatcherTimer _cursorTimer = new() { Interval = TimeSpan.FromSeconds(3) };
    private readonly DispatcherTimer _autoAdvance = new();

    public SlideShowWindow(SlideShowController controller, bool playMedia)
    {
        _controller = controller;
        Title = "Presentación — NovaSlides";
        Background = Brushes.Black;
        WindowStyle = WindowStyle.None;
        ResizeMode = ResizeMode.NoResize;
        ShowInTaskbar = true;
        Stage = new SlideStage(playMedia);
        Content = Stage;
        StageBinding.Bind(Stage, controller);
        Stage.MouseLeftButtonDown += (_, e) =>
        {
            if (e.Handled) return;
            if (Stage.IsBusy)
            {
                Stage.FinishTransition();
                Stage.FinishAnimations();
                return;
            }
            controller.Next();
        };
        MouseRightButtonUp += (_, e) =>
        {
            var menu = controller.BuildMenu();
            menu.PlacementTarget = this;
            menu.IsOpen = true;
            e.Handled = true;
        };
        MouseWheel += (_, e) =>
        {
            if (e.Delta < 0) controller.Next();
            else controller.Previous();
        };
        PreviewKeyDown += (_, e) =>
        {
            if (Stage.IsBusy && e.Key is Key.Right or Key.Space or Key.Enter or Key.Down or Key.PageDown or Key.N)
            {
                Stage.FinishTransition();
                Stage.FinishAnimations();
                e.Handled = true;
                return;
            }
            e.Handled = controller.HandleKey(e.Key == Key.System ? e.SystemKey : e.Key);
        };
        MouseMove += (_, _) =>
        {
            Cursor = null;
            _cursorTimer.Stop();
            _cursorTimer.Start();
        };
        _cursorTimer.Tick += (_, _) =>
        {
            _cursorTimer.Stop();
            Cursor = Cursors.None;
        };
        _cursorTimer.Start();

        // Avance automático tras el tiempo indicado en la transición.
        controller.SlideShown += _ => ScheduleAutoAdvance();
        controller.GroupPlayed += _ => ScheduleAutoAdvance();
        _autoAdvance.Tick += (_, _) =>
        {
            _autoAdvance.Stop();
            if (!controller.Ended && controller.Blank is null) controller.Next();
        };
    }

    public SlideStage Stage { get; }

    private void ScheduleAutoAdvance()
    {
        _autoAdvance.Stop();
        if (_controller.Slide.Transition.AdvanceAfterMs is not { } ms) return;
        // El tiempo empieza a contar cuando ya se mostraron todas las animaciones automáticas.
        _autoAdvance.Interval = TimeSpan.FromMilliseconds(Math.Max(200, ms + _controller.Slide.Transition.DurationMs));
        _autoAdvance.Start();
    }
}

/// <summary>Vista del moderador: diapositiva actual, siguiente, notas, cronómetro y controles.</summary>
public sealed class PresenterWindow : Window
{
    private static readonly Brush Panel = new SolidColorBrush(Color.FromRgb(0x2A, 0x2B, 0x30));
    private static readonly Brush Muted = new SolidColorBrush(Color.FromRgb(0xA8, 0xAB, 0xB3));
    private readonly SlideShowController _controller;
    private readonly Image _next = new() { Stretch = Stretch.Uniform };
    private readonly TextBlock _nextLabel = new() { Foreground = Muted, Margin = new Thickness(0, 0, 0, 6), FontSize = 14 };
    private readonly TextBlock _notes = new() { Foreground = Brushes.White, TextWrapping = TextWrapping.Wrap, FontSize = 20, LineHeight = 30 };
    private readonly TextBlock _timer = new() { Foreground = Brushes.White, FontSize = 30, FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center };
    private readonly TextBlock _clock = new() { Foreground = Muted, FontSize = 18, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(24, 0, 0, 0) };
    private readonly TextBlock _counter = new() { Foreground = Brushes.White, FontSize = 16, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(16, 0, 16, 0) };
    private readonly DispatcherTimer _tick = new() { Interval = TimeSpan.FromMilliseconds(500) };

    public PresenterWindow(SlideShowController controller, bool playMedia)
    {
        _controller = controller;
        Title = "Vista del moderador — NovaSlides";
        Background = new SolidColorBrush(Color.FromRgb(0x1E, 0x1F, 0x23));
        FontFamily = new FontFamily("Segoe UI");
        Foreground = Brushes.White;
        Stage = new SlideStage(playMedia);
        StageBinding.Bind(Stage, controller);

        var root = new Grid { Margin = new Thickness(20) };
        root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        root.RowDefinitions.Add(new RowDefinition());
        root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        root.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(62, GridUnitType.Star) });
        root.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(38, GridUnitType.Star) });

        // Cabecera: cronómetro y hora.
        var header = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 14) };
        header.Children.Add(_timer);
        header.Children.Add(SmallButton("", "Pausar o reanudar el cronómetro", () =>
        {
            if (controller.Stopwatch.IsRunning) controller.Stopwatch.Stop();
            else controller.Stopwatch.Start();
        }));
        header.Children.Add(SmallButton("", "Reiniciar el cronómetro", () => controller.Stopwatch.Restart()));
        header.Children.Add(_clock);
        Grid.SetColumnSpan(header, 2);
        root.Children.Add(header);

        // Diapositiva actual.
        var current = new Border { Background = Brushes.Black, Child = Stage, Margin = new Thickness(0, 0, 20, 0) };
        Grid.SetRow(current, 1);
        root.Children.Add(current);
        Stage.MouseLeftButtonDown += (_, e) =>
        {
            if (e.Handled) return;
            if (Stage.IsBusy) { Stage.FinishTransition(); Stage.FinishAnimations(); }
            else controller.Next();
        };

        // Siguiente y notas.
        var side = new Grid();
        side.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        side.RowDefinitions.Add(new RowDefinition { Height = new GridLength(38, GridUnitType.Star) });
        side.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        side.RowDefinitions.Add(new RowDefinition { Height = new GridLength(62, GridUnitType.Star) });
        side.Children.Add(_nextLabel);
        var nextBorder = new Border { Background = Panel, Padding = new Thickness(6), Child = _next, HorizontalAlignment = HorizontalAlignment.Left };
        Grid.SetRow(nextBorder, 1);
        side.Children.Add(nextBorder);
        var notesHeader = new DockPanel { Margin = new Thickness(0, 16, 0, 6) };
        var zoomOut = SmallButton("", "Reducir texto de las notas", () => _notes.FontSize = Math.Max(12, _notes.FontSize - 2));
        var zoomIn = SmallButton("", "Aumentar texto de las notas", () => _notes.FontSize = Math.Min(48, _notes.FontSize + 2));
        DockPanel.SetDock(zoomIn, Dock.Right);
        DockPanel.SetDock(zoomOut, Dock.Right);
        notesHeader.Children.Add(zoomIn);
        notesHeader.Children.Add(zoomOut);
        notesHeader.Children.Add(new TextBlock { Text = "Notas", Foreground = Muted, FontSize = 14, VerticalAlignment = VerticalAlignment.Center });
        Grid.SetRow(notesHeader, 2);
        side.Children.Add(notesHeader);
        var notesScroll = new ScrollViewer { Content = _notes, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Padding = new Thickness(12), Background = Panel };
        Grid.SetRow(notesScroll, 3);
        side.Children.Add(notesScroll);
        Grid.SetRow(side, 1);
        Grid.SetColumn(side, 1);
        root.Children.Add(side);

        // Controles.
        var footer = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 14, 0, 0) };
        footer.Children.Add(BigButton("  Anterior", controller.Previous));
        footer.Children.Add(_counter);
        footer.Children.Add(BigButton("Siguiente  ", controller.Next));
        footer.Children.Add(BigButton("Pantalla negra", () => controller.SetBlank(controller.Blank == Colors.Black ? null : Colors.Black), new Thickness(28, 0, 0, 0)));
        footer.Children.Add(BigButton("Ir a…", () =>
        {
            var menu = controller.BuildMenu();
            menu.PlacementTarget = this;
            menu.IsOpen = true;
        }, new Thickness(8, 0, 0, 0)));
        footer.Children.Add(BigButton("Finalizar presentación", controller.Exit, new Thickness(28, 0, 0, 0)));
        Grid.SetRow(footer, 2);
        Grid.SetColumnSpan(footer, 2);
        root.Children.Add(footer);
        Content = root;

        controller.SlideShown += _ => UpdateInfo();
        controller.GroupPlayed += _ => UpdateInfo();
        controller.EndReached += UpdateInfo;
        PreviewKeyDown += (_, e) => e.Handled = controller.HandleKey(e.Key == Key.System ? e.SystemKey : e.Key);
        _tick.Tick += (_, _) => UpdateClock();
        _tick.Start();
        Closed += (_, _) => _tick.Stop();
        UpdateClock();
    }

    public SlideStage Stage { get; }

    private static Button SmallButton(string glyph, string tip, Action action)
    {
        var b = new Button
        {
            Content = new TextBlock { Text = glyph, FontFamily = new FontFamily("Segoe Fluent Icons, Segoe MDL2 Assets"), FontSize = 16 },
            ToolTip = tip,
            Margin = new Thickness(10, 0, 0, 0),
            Padding = new Thickness(8, 6, 8, 6),
            Foreground = Brushes.White,
            Background = Panel,
            BorderThickness = new Thickness(0),
            Focusable = false,
            VerticalAlignment = VerticalAlignment.Center,
        };
        b.Click += (_, _) => action();
        return b;
    }

    private static Button BigButton(string text, Action action, Thickness? margin = null)
    {
        var b = new Button
        {
            Content = new TextBlock { Text = text, FontFamily = new FontFamily("Segoe UI, Segoe Fluent Icons, Segoe MDL2 Assets"), FontSize = 15 },
            Padding = new Thickness(16, 8, 16, 8),
            Margin = margin ?? new Thickness(0),
            Foreground = Brushes.White,
            Background = Panel,
            BorderThickness = new Thickness(0),
            Focusable = false,
        };
        b.Click += (_, _) => action();
        return b;
    }

    private void UpdateInfo()
    {
        var c = _controller;
        _counter.Text = c.Ended ? "Fin" : $"Diapositiva {c.SlideIndex + 1} de {c.Presentation.Slides.Count}";
        _notes.Text = c.Ended ? "" : c.Slide.Notes.Length > 0 ? c.Slide.Notes : "(Esta diapositiva no tiene notas)";
        var next = c.Ended ? null : c.Step < c.Groups ? c.Slide : c.NextSlide;
        _nextLabel.Text = c.Ended ? "Fin de la presentación"
            : c.Step < c.Groups ? $"Siguiente: animación {c.Step + 1} de {c.Groups}"
            : next is null ? "Siguiente: fin de la presentación" : $"Siguiente: diapositiva {c.Presentation.Slides.IndexOf(next) + 1}";
        _next.Source = next is null ? null : SlideImages.Render(next, c.Presentation, 480);
    }

    private void UpdateClock()
    {
        var e = _controller.Stopwatch.Elapsed;
        _timer.Text = $"{(int)e.TotalHours:00}:{e.Minutes:00}:{e.Seconds:00}";
        _clock.Text = DateTime.Now.ToString("h:mm tt", CultureInfo.GetCultureInfo("es-DO"));
    }
}

/// <summary>Monitores conectados (para poner la presentación y la vista del moderador en pantallas distintas).</summary>
internal static class Monitors
{
    public sealed record Monitor(int X, int Y, int Width, int Height, bool Primary);

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeRect { public int Left, Top, Right, Bottom; }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct MonitorInfo
    {
        public int Size;
        public NativeRect Monitor;
        public NativeRect Work;
        public uint Flags;
    }

    private delegate bool MonitorEnumProc(IntPtr monitor, IntPtr hdc, ref NativeRect rect, IntPtr data);

    [DllImport("user32.dll")]
    private static extern bool EnumDisplayMonitors(IntPtr hdc, IntPtr clip, MonitorEnumProc callback, IntPtr data);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern bool GetMonitorInfo(IntPtr monitor, ref MonitorInfo info);

    [DllImport("user32.dll")]
    private static extern IntPtr MonitorFromWindow(IntPtr hwnd, uint flags);

    [DllImport("user32.dll")]
    private static extern bool SetWindowPos(IntPtr hwnd, IntPtr after, int x, int y, int cx, int cy, uint flags);

    public static List<Monitor> All()
    {
        var list = new List<Monitor>();
        EnumDisplayMonitors(IntPtr.Zero, IntPtr.Zero, (IntPtr handle, IntPtr _, ref NativeRect _, IntPtr _) =>
        {
            if (Info(handle) is { } m) list.Add(m);
            return true;
        }, IntPtr.Zero);
        return list.OrderByDescending(m => m.Primary).ToList();
    }

    private static Monitor? Info(IntPtr handle)
    {
        var info = new MonitorInfo { Size = Marshal.SizeOf<MonitorInfo>() };
        if (!GetMonitorInfo(handle, ref info)) return null;
        var r = info.Monitor;
        return new Monitor(r.Left, r.Top, r.Right - r.Left, r.Bottom - r.Top, (info.Flags & 1) != 0);
    }

    public static Monitor? Of(Window? window)
    {
        if (window is null) return null;
        var hwnd = new WindowInteropHelper(window).Handle;
        return hwnd == IntPtr.Zero ? null : Info(MonitorFromWindow(hwnd, 2));
    }

    /// <summary>Coloca la ventana a pantalla completa en el monitor indicado.</summary>
    public static void PlaceFullScreen(Window window, Monitor monitor, bool fullScreen)
    {
        window.WindowStartupLocation = WindowStartupLocation.Manual;
        if (fullScreen)
        {
            window.WindowStyle = WindowStyle.None;
            window.ResizeMode = ResizeMode.NoResize;
            window.Topmost = true;
        }
        window.SourceInitialized += (_, _) =>
        {
            var hwnd = new WindowInteropHelper(window).Handle;
            SetWindowPos(hwnd, IntPtr.Zero, monitor.X, monitor.Y, monitor.Width, monitor.Height, 0x0004 | 0x0010);
            window.WindowState = WindowState.Maximized;
        };
    }
}

/// <summary>Inicia la presentación con las ventanas adecuadas según los monitores disponibles.</summary>
public static class SlideShowLauncher
{
    private static bool _running;

    public static void Start(Presentation source, int startSlide, bool usePresenterView, bool rehearse, Window? owner, Action<int> onFinished)
    {
        if (_running) return;
        if (source.Slides.Count == 0) return;
        var presentation = source.Clone();
        var controller = new SlideShowController(presentation, startSlide);
        var monitors = Monitors.All();
        var ownerMonitor = Monitors.Of(owner) ?? monitors.FirstOrDefault() ?? new Monitors.Monitor(0, 0, 1920, 1080, true);
        var windows = new List<Window>();

        if (rehearse)
        {
            var presenter = new PresenterWindow(controller, playMedia: true);
            Monitors.PlaceFullScreen(presenter, ownerMonitor, fullScreen: false);
            windows.Add(presenter);
        }
        else if (usePresenterView && monitors.Count >= 2)
        {
            var audienceMonitor = monitors.FirstOrDefault(m => m != ownerMonitor && !(m.X == ownerMonitor.X && m.Y == ownerMonitor.Y)) ?? monitors[1];
            var audience = new SlideShowWindow(controller, playMedia: true);
            Monitors.PlaceFullScreen(audience, audienceMonitor, fullScreen: true);
            var presenter = new PresenterWindow(controller, playMedia: false);
            Monitors.PlaceFullScreen(presenter, ownerMonitor, fullScreen: false);
            windows.Add(audience);
            windows.Add(presenter);
        }
        else
        {
            var audience = new SlideShowWindow(controller, playMedia: true);
            Monitors.PlaceFullScreen(audience, ownerMonitor, fullScreen: true);
            windows.Add(audience);
        }

        _running = true;
        var closing = false;
        void Finish()
        {
            if (closing) return;
            closing = true;
            foreach (var w in windows) w.Close();
            _running = false;
            SlideStage.CleanupMedia();
            owner?.Activate();
            onFinished(controller.SlideIndex);
        }
        controller.ExitRequested += Finish;
        foreach (var w in windows)
        {
            w.Closed += (_, _) => Finish();
            w.Show();
        }
        windows[^1].Activate();
        windows[0].Dispatcher.BeginInvoke(DispatcherPriority.Loaded, controller.Begin);
    }
}

/// <summary>Vistas previas en el editor: la transición o las animaciones de la diapositiva actual.</summary>
public static class PreviewOverlay
{
    public static void PlayTransition(Grid host, Presentation presentation, Slide? previous, Slide slide)
    {
        var stage = Attach(host);
        var p = presentation.Clone();
        var index = presentation.Slides.IndexOf(slide);
        var target = p.Slides[index];
        if (previous is not null) stage.ShowSlide(p, p.Slides[index - 1], int.MaxValue, false);
        else stage.ShowFirst(p, target, 0);
        stage.ShowSlide(p, target, int.MaxValue, true);
        Detach(host, stage, slide.Transition.DurationMs + 400);
    }

    public static void PlayAnimations(Grid host, Presentation presentation, Slide slide)
    {
        var groups = AnimationXml.Groups(slide).Count;
        if (groups == 0) return;
        var stage = Attach(host);
        var p = presentation.Clone();
        var target = p.Slides[presentation.Slides.IndexOf(slide)];
        stage.ShowSlide(p, target, 0, false);
        var next = 0;
        void PlayNext()
        {
            if (next >= groups)
            {
                Detach(host, stage, 600);
                return;
            }
            stage.PlayGroup(next++);
        }
        stage.Idle += (_, _) => stage.Dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() =>
        {
            var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(350) };
            timer.Tick += (_, _) => { timer.Stop(); PlayNext(); };
            timer.Start();
        }));
        PlayNext();
    }

    private static SlideStage Attach(Grid host)
    {
        foreach (var old in host.Children.OfType<SlideStage>().ToList()) host.Children.Remove(old);
        var stage = new SlideStage(playMedia: false) { Margin = new Thickness(28), Background = Brushes.Transparent, Cursor = Cursors.Hand, ToolTip = "Vista previa (clic para cerrar)" };
        stage.MouseLeftButtonDown += (_, _) => host.Children.Remove(stage);
        host.Children.Add(stage);
        return stage;
    }

    private static void Detach(Grid host, SlideStage stage, double afterMs)
    {
        var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(afterMs) };
        timer.Tick += (_, _) =>
        {
            timer.Stop();
            if (!stage.IsBusy) host.Children.Remove(stage);
            else timer.Start();
        };
        timer.Start();
    }
}
