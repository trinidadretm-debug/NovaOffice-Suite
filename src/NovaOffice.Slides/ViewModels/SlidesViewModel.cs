using System.Collections.ObjectModel;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Microsoft.Win32;
using NovaOffice.Calc.Engine;
using NovaOffice.Proofing;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Rendering;
using NovaOffice.Slides.Show;
using NovaOffice.Slides.Views;
using NovaOffice.UI.Dialogs;
using MediaElement = NovaOffice.Slides.Engine.MediaElement;

namespace NovaOffice.Slides.ViewModels;

/// <summary>Miniatura de una diapositiva en el panel izquierdo.</summary>
public sealed partial class SlideThumb : ObservableObject
{
    [ObservableProperty] private int _number;
    [ObservableProperty] private ImageSource? _image;
    [ObservableProperty] private bool _isHidden;
    [ObservableProperty] private bool _hasEffects;
    [ObservableProperty] private string _title = "";
}

/// <summary>Color ofrecido en los menús (los del tema se guardan como "accent1"…).</summary>
public sealed record ColorOption(string Name, string? Value, Brush Brush);

/// <summary>Forma de la galería del menú Formas.</summary>
public sealed record ShapeChoice(string Id, string Name, Geometry Icon);

/// <summary>Tarjeta de la galería de temas.</summary>
public sealed record ThemeCard(SlideTheme Theme)
{
    public string Name => Theme.Name;
    public Brush Background => Theme.BackgroundTo is { } to
        ? new LinearGradientBrush(((SolidColorBrush)SlideRenderer.Brush(Theme.Background)).Color, ((SolidColorBrush)SlideRenderer.Brush(to)).Color, 90)
        : SlideRenderer.Brush(Theme.Background);
    public Brush Text => SlideRenderer.Brush(Theme.TextColor);
    public FontFamily Font => SlideRenderer.Font(Theme.MajorFont);
    public IReadOnlyList<Brush> Accents => Theme.Accents.Take(4).Select(a => (Brush)SlideRenderer.Brush(a)).ToList();
}

/// <summary>Elemento del panel de animación.</summary>
public sealed record AnimationItem(int Order, string Label, SlideAnimation Animation)
{
    public string Text => $"{Order}. {Label}";
}

/// <summary>Estado y comandos de NovaSlides. Todo cambio pasa por <see cref="Commit"/> para poder deshacerlo.</summary>
public sealed partial class SlidesViewModel : ObservableObject, ISlideEditorHost
{
    private const string ClipboardFormat = "NovaOffice.Slides.Elements";
    private static List<SlideElement> _clipElements = new();
    private static List<Slide> _clipSlides = new();
    private static string _clipToken = "";
    private static int _pasteCount;

    private readonly SlidesDocument _document;
    private readonly DispatcherTimer _thumbTimer;
    private readonly Queue<int> _thumbQueue = new();
    private bool _loadingState;
    private string _notesCommitted = "";

    public SlidesViewModel(SlidesDocument document, SlideCanvas canvas)
    {
        _document = document;
        Canvas = canvas;
        canvas.Attach(this);
        canvas.SelectionChanged += (_, _) => OnSelectionChanged();
        canvas.EditingChanged += (_, _) => { RefreshFormatting(); OnPropertyChanged(nameof(IsEditingText)); };
        canvas.Editor.SelectionChanged += (_, _) => { if (canvas.IsEditingText) RefreshFormatting(); };
        canvas.InsertCompleted += (_, _) => InsertingShape = false;
        canvas.ZoomChanged += (_, _) => OnPropertyChanged(nameof(ZoomText));
        _thumbTimer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(30) };
        _thumbTimer.Tick += (_, _) => RenderQueuedThumb();
        document.Services.Proofing.RulesChanged += (_, _) => Application.Current?.Dispatcher.BeginInvoke(() => canvas.SpellEnabled = SpellEnabled);
        Themes = SlideThemes.All.Select(t => new ThemeCard(t)).ToList();
        RebuildThumbs();
        GoTo(0);
    }

    public SlideCanvas Canvas { get; }
    public Presentation Presentation => _document.Presentation;
    public ProofingService Proofing => _document.Services.Proofing;
    public ObservableCollection<SlideThumb> Thumbs { get; } = new();
    public ObservableCollection<AnimationItem> AnimationItems { get; } = new();
    public IReadOnlyList<ThemeCard> Themes { get; }
    public Slide CurrentSlide => IsMasterView ? Presentation.Master : Presentation.Slides[Math.Clamp(CurrentIndex, 0, Presentation.Slides.Count - 1)];
    public bool IsEditingText => Canvas.IsEditingText;

    public static IReadOnlyList<string> FontFamilies { get; } =
        Fonts.SystemFontFamilies.Select(f => f.Source).OrderBy(n => n, StringComparer.CurrentCultureIgnoreCase).ToList();

    public static IReadOnlyList<string> FontSizes { get; } = new[] { "10", "12", "14", "16", "18", "20", "24", "28", "32", "36", "40", "44", "54", "60", "72", "96" };

    public static IReadOnlyList<(string Text, double Value)> Durations { get; } = new[] { ("0,25 s", 250.0), ("0,5 s", 500.0), ("0,75 s", 750.0), ("1 s", 1000.0), ("1,5 s", 1500.0), ("2 s", 2000.0), ("3 s", 3000.0) };

    public IReadOnlyList<ColorOption> ColorOptions
    {
        get
        {
            var t = Presentation.Theme;
            var list = new List<ColorOption>
            {
                new("Texto del tema", "tx1", SlideRenderer.Brush(t.Resolve("tx1"))),
                new("Fondo del tema", "bg1", SlideRenderer.Brush(t.Resolve("bg1"))),
            };
            for (var i = 1; i <= 6; i++) list.Add(new ColorOption($"Énfasis {i}", $"accent{i}", SlideRenderer.Brush(t.Resolve($"accent{i}"))));
            foreach (var (name, hex) in new[] { ("Negro", "#000000"), ("Blanco", "#FFFFFF"), ("Gris", "#808080"), ("Rojo", "#C00000"), ("Naranja", "#ED7D31"), ("Amarillo", "#FFC000"), ("Verde", "#00B050"), ("Azul", "#0070C0"), ("Morado", "#7030A0") })
                list.Add(new ColorOption(name, hex, SlideRenderer.Brush(hex)));
            return list;
        }
    }

    public IReadOnlyList<ColorOption> FillOptions => new[] { new ColorOption("Sin relleno", null, Brushes.Transparent) }.Concat(ColorOptions).ToList();

    // ─────────────────────────────── Navegación ───────────────────────────────

    [ObservableProperty] private int _currentIndex = -1;
    [ObservableProperty] private string _slideStatus = "";
    [ObservableProperty] private string _notesText = "";
    [ObservableProperty] private bool _isSorterView;
    /// <summary>Editando el patrón: lo que se inserte sale en todas las diapositivas.</summary>
    [ObservableProperty] private bool _isMasterView;
    [ObservableProperty] private bool _showNotes = true;
    [ObservableProperty] private bool _showAnimationPane;
    [ObservableProperty] private bool _usePresenterView = true;
    [ObservableProperty] private bool _insertingShape;

    partial void OnCurrentIndexChanged(int value)
    {
        if (value < 0 || value >= Presentation.Slides.Count) return;
        CommitNotes();
        // Ir a una diapositiva cierra el patrón; deshacer dentro del patrón no.
        if (!_restoring) IsMasterView = false;
        ShowCurrent();
    }

    private void ShowCurrent()
    {
        Canvas.SetSlide(Presentation, CurrentSlide);
        _loadingState = true;
        NotesText = CurrentSlide.Notes;
        _notesCommitted = NotesText;
        _loadingState = false;
        UpdateStatus();
        RefreshSlideState();
    }

    [RelayCommand]
    private void GoTo(int index)
    {
        if (Presentation.Slides.Count == 0) return;
        index = Math.Clamp(index, 0, Presentation.Slides.Count - 1);
        if (index == CurrentIndex) Canvas.SetSlide(Presentation, CurrentSlide);
        CurrentIndex = index;
    }

    private void UpdateStatus()
    {
        SlideStatus = IsMasterView ? "Patrón de diapositivas" : $"Diapositiva {CurrentIndex + 1} de {Presentation.Slides.Count}";
    }

    partial void OnIsSorterViewChanged(bool value)
    {
        if (value) Canvas.EndTextEdit();
    }

    // ─────────────────────────────── Cambios y deshacer ───────────────────────────────

    public void Commit(string description, Action change)
    {
        var before = Presentation.Clone();
        var index = CurrentIndex;
        change();
        Push(description, before, index);
    }

    public void PushChange(string description, Presentation before) => Push(description, before, CurrentIndex);

    private void Push(string description, Presentation before, int indexBefore)
    {
        var after = Presentation.Clone();
        _document.Undo.Push(new PresentationChange(description, Presentation, before, after, indexBefore, CurrentIndex, OnRestored));
        AfterChange(structural: before.Slides.Count != Presentation.Slides.Count || !ReferenceEquals(before.Theme, Presentation.Theme) || before.SlideWidth != Presentation.SlideWidth);
    }

    private bool _restoring;

    private void OnRestored(int index)
    {
        Canvas.EndTextEdit();
        RebuildThumbs();
        var target = Math.Clamp(index, 0, Presentation.Slides.Count - 1);
        _restoring = true;
        try
        {
            if (target == CurrentIndex) OnCurrentIndexChanged(target);
            else CurrentIndex = target;
        }
        finally { _restoring = false; }
        OnPropertyChanged(nameof(ColorOptions));
        OnPropertyChanged(nameof(FillOptions));
    }

    private void AfterChange(bool structural)
    {
        if (structural || IsMasterView)
        {
            RebuildThumbs();
            OnPropertyChanged(nameof(ColorOptions));
            OnPropertyChanged(nameof(FillOptions));
        }
        else QueueThumb(CurrentIndex);
        Canvas.Refresh();
        UpdateStatus();
        RefreshSlideState();
    }

    public void OnTextEditing() => _document.MarkTyping();

    /// <summary>Copia con el texto en edición y las notas sin confirmar (autoguardado).</summary>
    public Presentation SnapshotWithPendingEdits()
    {
        if (!Canvas.IsEditingText && NotesText == _notesCommitted) return Presentation;
        var copy = Presentation.Clone();
        Canvas.ApplyPendingText(copy, CurrentIndex);
        if (!IsMasterView && CurrentIndex >= 0 && CurrentIndex < copy.Slides.Count) copy.Slides[CurrentIndex].Notes = NotesText;
        return copy;
    }

    public void CommitPendingEdits()
    {
        Canvas.EndTextEdit();
        CommitNotes();
    }

    public void CommitNotes()
    {
        if (_loadingState || CurrentIndex < 0 || CurrentIndex >= Presentation.Slides.Count) return;
        var text = NotesText ?? "";
        if (text == _notesCommitted || text == CurrentSlide.Notes)
        {
            _notesCommitted = text;
            return;
        }
        var slide = CurrentSlide;
        _notesCommitted = text;
        Commit("Notas del orador", () => slide.Notes = text);
    }

    /// <summary>Vuelve a mostrar las notas de la diapositiva actual (tras un cambio hecho desde fuera, como la IA).</summary>
    public void ReloadNotes()
    {
        if (CurrentIndex < 0 || CurrentIndex >= Presentation.Slides.Count) return;
        _loadingState = true;
        NotesText = CurrentSlide.Notes;
        _notesCommitted = NotesText;
        _loadingState = false;
    }

    partial void OnNotesTextChanged(string value)
    {
        if (!_loadingState && value != _notesCommitted) _document.MarkTyping();
    }

    // ─────────────────────────────── Miniaturas ───────────────────────────────

    private void RebuildThumbs()
    {
        while (Thumbs.Count > Presentation.Slides.Count) Thumbs.RemoveAt(Thumbs.Count - 1);
        while (Thumbs.Count < Presentation.Slides.Count) Thumbs.Add(new SlideThumb());
        _thumbQueue.Clear();
        for (var i = 0; i < Thumbs.Count; i++)
        {
            UpdateThumbInfo(i);
            _thumbQueue.Enqueue(i);
        }
        // La actual primero, para que se vea enseguida.
        if (CurrentIndex >= 0 && CurrentIndex < Thumbs.Count) RenderThumb(CurrentIndex);
        _thumbTimer.Start();
    }

    private void UpdateThumbInfo(int i)
    {
        var slide = Presentation.Slides[i];
        var thumb = Thumbs[i];
        thumb.Number = i + 1;
        thumb.IsHidden = slide.Hidden;
        thumb.HasEffects = slide.Transition.Kind != TransitionKind.None || slide.Animations.Count > 0;
        thumb.Title = slide.TitleText;
    }

    public void QueueThumb(int index)
    {
        if (index < 0 || index >= Thumbs.Count) return;
        UpdateThumbInfo(index);
        if (!_thumbQueue.Contains(index)) _thumbQueue.Enqueue(index);
        _thumbTimer.Start();
    }

    private void RenderQueuedThumb()
    {
        if (_thumbQueue.Count == 0)
        {
            _thumbTimer.Stop();
            return;
        }
        RenderThumb(_thumbQueue.Dequeue());
    }

    private void RenderThumb(int index)
    {
        if (index < 0 || index >= Thumbs.Count || index >= Presentation.Slides.Count) return;
        var width = IsSorterView ? 320 : 240;
        Thumbs[index].Image = SlideImages.Render(Presentation.Slides[index], Presentation, width);
    }

    // ─────────────────────────────── Diapositivas ───────────────────────────────

    [RelayCommand]
    private void NewSlide(string? layoutName)
    {
        Canvas.EndTextEdit();
        var layout = Enum.TryParse<SlideLayout>(layoutName, out var l) ? l
            : CurrentSlide.Layout == SlideLayout.Title ? SlideLayout.TitleAndContent : CurrentSlide.Layout;
        var index = CurrentIndex + 1;
        Commit("Nueva diapositiva", () =>
        {
            Presentation.Slides.Insert(index, SlideFactory.Create(Presentation, layout));
            CurrentIndex = index;
        });
    }

    [RelayCommand]
    private void ChangeLayout(string? layoutName)
    {
        if (!Enum.TryParse<SlideLayout>(layoutName, out var layout)) return;
        Canvas.EndTextEdit();
        var slide = CurrentSlide;
        Commit("Diseño de diapositiva", () => SlideFactory.ApplyLayout(Presentation, slide, layout));
    }

    [RelayCommand]
    private void ResetSlide()
    {
        Canvas.EndTextEdit();
        var slide = CurrentSlide;
        Commit("Restablecer diapositiva", () =>
        {
            // Devuelve los marcadores a su posición y formato del diseño, conservando el texto.
            var fresh = SlideFactory.Placeholders(slide.Layout, Presentation.SlideWidth, Presentation.SlideHeight);
            foreach (var ph in slide.Elements.OfType<ShapeElement>().Where(s => s.IsPlaceholder))
            {
                var match = fresh.FirstOrDefault(f => f.Role == ph.Role && (TextDefaults.IsHeading(f.Role) || f.PlaceholderIndex == ph.PlaceholderIndex));
                if (match is null) continue;
                ph.SetBounds(match.X, match.Y, match.Width, match.Height);
                ph.Rotation = 0;
                ph.Text.Anchor = match.Text.Anchor;
                var align = match.Text.Paragraphs[0].Align;
                foreach (var p in ph.Text.Paragraphs)
                {
                    p.Align = align;
                    foreach (var r in p.Runs) { r.Size = null; r.Color = null; r.Font = null; }
                }
            }
            slide.Background = null;
        });
    }

    [RelayCommand]
    private void DuplicateSlide()
    {
        Canvas.EndTextEdit();
        var index = CurrentIndex + 1;
        var copy = CurrentSlide.Clone();
        Commit("Duplicar diapositiva", () =>
        {
            Presentation.Slides.Insert(index, copy);
            CurrentIndex = index;
        });
    }

    [RelayCommand]
    private void DeleteSlide()
    {
        Canvas.EndTextEdit();
        if (Presentation.Slides.Count <= 1)
        {
            DialogBuilder.Info(Owner, "La presentación debe tener al menos una diapositiva.", "NovaSlides");
            return;
        }
        var index = CurrentIndex;
        Commit("Eliminar diapositiva", () =>
        {
            Presentation.Slides.RemoveAt(index);
            CurrentIndex = Math.Min(index, Presentation.Slides.Count - 1);
        });
    }

    [RelayCommand]
    private void HideSlide()
    {
        var slide = CurrentSlide;
        Commit(slide.Hidden ? "Mostrar diapositiva" : "Ocultar diapositiva", () => slide.Hidden = !slide.Hidden);
    }

    public void MoveSlide(int from, int to)
    {
        if (from == to || from < 0 || to < 0 || from >= Presentation.Slides.Count || to >= Presentation.Slides.Count) return;
        Canvas.EndTextEdit();
        Commit("Mover diapositiva", () =>
        {
            var slide = Presentation.Slides[from];
            Presentation.Slides.RemoveAt(from);
            Presentation.Slides.Insert(to, slide);
            CurrentIndex = to;
        });
        RebuildThumbs();
    }

    [RelayCommand]
    private void MoveSlideBy(string? delta)
    {
        if (int.TryParse(delta, out var d)) MoveSlide(CurrentIndex, Math.Clamp(CurrentIndex + d, 0, Presentation.Slides.Count - 1));
    }

    [RelayCommand]
    private void CopySlide()
    {
        _clipSlides = new List<Slide> { CurrentSlide.Clone() };
    }

    [RelayCommand]
    private void PasteSlide()
    {
        if (_clipSlides.Count == 0) return;
        var index = CurrentIndex + 1;
        var copies = _clipSlides.Select(s => s.Clone()).ToList();
        Commit("Pegar diapositiva", () =>
        {
            Presentation.Slides.InsertRange(index, copies);
            CurrentIndex = index;
        });
    }

    // ─────────────────────────────── Selección y formato ───────────────────────────────

    [ObservableProperty] private string? _selectedFont;
    [ObservableProperty] private string? _selectedFontSize;
    [ObservableProperty] private bool _isBold;
    [ObservableProperty] private bool _isItalic;
    [ObservableProperty] private bool _isUnderline;
    [ObservableProperty] private string _currentAlign = "";
    [ObservableProperty] private string _currentBullet = "";
    [ObservableProperty] private bool _hasSelection;
    [ObservableProperty] private bool _hasTextTarget;
    [ObservableProperty] private string _selectionInfo = "";

    private void OnSelectionChanged()
    {
        HasSelection = Canvas.Selection.Count > 0;
        HasTextTarget = TextTargets().Any();
        SelectionInfo = Canvas.Selection.Count switch
        {
            0 => "",
            1 => Canvas.Selection[0].Name,
            var n => $"{n} objetos seleccionados",
        };
        RefreshFormatting();
        RefreshAnimationState();
    }

    private void RefreshFormatting()
    {
        _loadingState = true;
        try
        {
            if (Canvas.IsEditingText)
            {
                var sel = Canvas.Editor.Selection;
                IsBold = sel.GetPropertyValue(TextElement.FontWeightProperty) is FontWeight w && w.ToOpenTypeWeight() >= 600;
                IsItalic = sel.GetPropertyValue(TextElement.FontStyleProperty) is FontStyle s && s == FontStyles.Italic;
                IsUnderline = sel.GetPropertyValue(Inline.TextDecorationsProperty) is TextDecorationCollection d && d.Any(x => x.Location == TextDecorationLocation.Underline);
                SelectedFont = sel.GetPropertyValue(TextElement.FontFamilyProperty) is FontFamily f ? f.Source.Split(',')[0].Trim() : null;
                SelectedFontSize = sel.GetPropertyValue(TextElement.FontSizeProperty) is double size ? size.ToString("0.#", CultureInfo.InvariantCulture) : null;
                CurrentAlign = sel.GetPropertyValue(Block.TextAlignmentProperty) switch
                {
                    TextAlignment.Center => "center", TextAlignment.Right => "right", TextAlignment.Justify => "justify", TextAlignment.Left => "left", _ => "",
                };
                CurrentBullet = Canvas.Editor.CaretPosition.Paragraph?.Parent is ListItem { Parent: List list } ? list.MarkerStyle == TextMarkerStyle.Decimal ? "number" : "bullet" : "none";
                return;
            }
            var targets = TextTargets().ToList();
            var run = targets.SelectMany(t => t.Body.AllRuns).FirstOrDefault(r => r.Text.Length > 0) ?? targets.SelectMany(t => t.Body.AllRuns).FirstOrDefault();
            var first = targets.FirstOrDefault();
            var heading = first.Role is { } role && TextDefaults.IsHeading(role);
            IsBold = run?.Bold == true || first.ForceBold;
            IsItalic = run?.Italic == true;
            IsUnderline = run?.Underline == true;
            SelectedFont = first.Body is null ? null : run?.Font ?? (heading ? Presentation.Theme.MajorFont : Presentation.Theme.MinorFont);
            SelectedFontSize = first.Body is null ? null : (run?.Size ?? TextDefaults.Size(first.Role ?? PlaceholderRole.None)).ToString("0.#", CultureInfo.InvariantCulture);
            var para = first.Body?.Paragraphs.FirstOrDefault();
            CurrentAlign = para?.Align.ToString().ToLowerInvariant() ?? "";
            CurrentBullet = para?.Bullet switch { BulletKind.Bullet => "bullet", BulletKind.Number => "number", BulletKind.None => "none", _ => "" };
        }
        finally
        {
            _loadingState = false;
        }
    }

    /// <summary>Textos afectados por el formato cuando no se está escribiendo: formas seleccionadas y celdas de tablas.</summary>
    private IEnumerable<(TextBody Body, PlaceholderRole? Role, bool ForceBold)> TextTargets()
    {
        foreach (var e in Canvas.Selection)
            foreach (var t in TextTargets(e)) yield return t;
    }

    private static IEnumerable<(TextBody Body, PlaceholderRole? Role, bool ForceBold)> TextTargets(SlideElement e)
    {
        switch (e)
        {
            case ShapeElement { IsLine: false } s:
                yield return (s.Text, s.Role, false);
                break;
            case TableElement t:
                for (var r = 0; r < t.RowCount; r++)
                    foreach (var c in t.Rows[r]) yield return (c.Text, PlaceholderRole.None, t.HeaderRow && r == 0);
                break;
            case GroupElement g:
                foreach (var child in g.Children)
                    foreach (var x in TextTargets(child)) yield return x;
                break;
        }
    }

    /// <summary>Aplica un formato de carácter: a la selección del editor o a todo el texto de los objetos seleccionados.</summary>
    private void FormatRuns(string description, Action<TextRun> apply, Action<TextSelection> editorApply)
    {
        if (Canvas.IsEditingText)
        {
            editorApply(Canvas.Editor.Selection);
            Canvas.Editor.Focus();
            RefreshFormatting();
            return;
        }
        var targets = TextTargets().ToList();
        if (targets.Count == 0) return;
        Commit(description, () =>
        {
            foreach (var (body, _, _) in targets)
            foreach (var p in body.Paragraphs)
            {
                if (p.Runs.Count == 0) p.Runs.Add(new TextRun());
                foreach (var r in p.Runs) apply(r);
            }
        });
        RefreshFormatting();
    }

    private void FormatParagraphs(string description, Action<TextParagraph> apply, Action editorApply)
    {
        if (Canvas.IsEditingText)
        {
            editorApply();
            Canvas.Editor.Focus();
            RefreshFormatting();
            return;
        }
        var targets = TextTargets().ToList();
        if (targets.Count == 0) return;
        Commit(description, () =>
        {
            foreach (var (body, _, _) in targets)
            foreach (var p in body.Paragraphs) apply(p);
        });
        RefreshFormatting();
    }

    private void FormatBodies(string description, Action<TextBody> apply)
    {
        Canvas.EndTextEdit();
        var targets = TextTargets().ToList();
        if (targets.Count == 0) return;
        Commit(description, () => { foreach (var (body, _, _) in targets) apply(body); });
    }

    partial void OnSelectedFontChanged(string? value)
    {
        if (_loadingState || string.IsNullOrWhiteSpace(value)) return;
        var family = value.Trim();
        FormatRuns("Fuente", r => r.Font = family, s => s.ApplyPropertyValue(TextElement.FontFamilyProperty, SlideRenderer.Font(family)));
    }

    partial void OnSelectedFontSizeChanged(string? value)
    {
        if (_loadingState || !double.TryParse(value?.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var size) || size is < 1 or > 400) return;
        FormatRuns("Tamaño de fuente", r => r.Size = size, s => s.ApplyPropertyValue(TextElement.FontSizeProperty, size));
    }

    [RelayCommand]
    private void GrowFont(string? direction)
    {
        var up = direction != "-1";
        double Next(double s) => up ? FontSizes.Select(double.Parse).FirstOrDefault(v => v > s + 0.1, s + 4) : FontSizes.Select(double.Parse).LastOrDefault(v => v < s - 0.1, Math.Max(1, s - 2));
        if (Canvas.IsEditingText)
        {
            var current = Canvas.Editor.Selection.GetPropertyValue(TextElement.FontSizeProperty) is double d ? d : 18;
            Canvas.Editor.Selection.ApplyPropertyValue(TextElement.FontSizeProperty, Next(current));
            RefreshFormatting();
            return;
        }
        var roles = TextTargets().ToList();
        if (roles.Count == 0) return;
        Commit(up ? "Aumentar tamaño" : "Reducir tamaño", () =>
        {
            foreach (var (body, role, _) in roles)
            foreach (var p in body.Paragraphs)
            {
                if (p.Runs.Count == 0) p.Runs.Add(new TextRun());
                foreach (var r in p.Runs) r.Size = Next(r.Size ?? TextDefaults.Size(role ?? PlaceholderRole.None, p.Level));
            }
        });
        RefreshFormatting();
    }

    [RelayCommand]
    private void Bold() => FormatRuns("Negrita", r => r.Bold = !IsBold, _ => EditingCommands.ToggleBold.Execute(null, Canvas.Editor));

    [RelayCommand]
    private void Italic() => FormatRuns("Cursiva", r => r.Italic = !IsItalic, _ => EditingCommands.ToggleItalic.Execute(null, Canvas.Editor));

    [RelayCommand]
    private void Underline() => FormatRuns("Subrayado", r => r.Underline = !IsUnderline, _ => EditingCommands.ToggleUnderline.Execute(null, Canvas.Editor));

    [RelayCommand]
    private void Strike()
    {
        var strike = !(TextTargets().SelectMany(t => t.Body.AllRuns).FirstOrDefault()?.Strike ?? false);
        FormatRuns("Tachado", r => r.Strike = strike, s =>
        {
            var current = s.GetPropertyValue(Inline.TextDecorationsProperty) as TextDecorationCollection;
            var has = current?.Any(d => d.Location == TextDecorationLocation.Strikethrough) == true;
            s.ApplyPropertyValue(Inline.TextDecorationsProperty, has ? new TextDecorationCollection() : TextDecorations.Strikethrough);
        });
    }

    [RelayCommand]
    private void FontColor(ColorOption? option)
    {
        if (option?.Value is not { } color) return;
        FormatRuns("Color de fuente", r => r.Color = color, s => s.ApplyPropertyValue(TextElement.ForegroundProperty, SlideRenderer.Brush(Presentation.Theme, color)));
    }

    [RelayCommand]
    private void ClearFormat() => FormatRuns("Borrar formato", r =>
    {
        r.Bold = r.Italic = r.Underline = r.Strike = false;
        r.Size = null;
        r.Color = null;
        r.Font = null;
    }, s => s.ClearAllProperties());

    [RelayCommand]
    private void Align(string? where)
    {
        var align = where switch { "center" => TextAlign.Center, "right" => TextAlign.Right, "justify" => TextAlign.Justify, _ => TextAlign.Left };
        FormatParagraphs("Alinear texto", p => p.Align = align, () =>
        {
            var command = where switch { "center" => EditingCommands.AlignCenter, "right" => EditingCommands.AlignRight, "justify" => EditingCommands.AlignJustify, _ => EditingCommands.AlignLeft };
            command.Execute(null, Canvas.Editor);
        });
    }

    [RelayCommand]
    private void Bullets(string? kind)
    {
        var bullet = kind == "number" ? BulletKind.Number : BulletKind.Bullet;
        var turnOff = CurrentBullet == (bullet == BulletKind.Number ? "number" : "bullet");
        FormatParagraphs("Viñetas", p => p.Bullet = turnOff ? BulletKind.None : bullet, () =>
        {
            if (bullet == BulletKind.Number) EditingCommands.ToggleNumbering.Execute(null, Canvas.Editor);
            else EditingCommands.ToggleBullets.Execute(null, Canvas.Editor);
        });
    }

    [RelayCommand]
    private void Indent(string? direction)
    {
        var up = direction == "-1";
        FormatParagraphs(up ? "Disminuir nivel" : "Aumentar nivel", p => p.Level = Math.Clamp(p.Level + (up ? -1 : 1), 0, 4), () =>
        {
            if (up) EditingCommands.DecreaseIndentation.Execute(null, Canvas.Editor);
            else EditingCommands.IncreaseIndentation.Execute(null, Canvas.Editor);
        });
    }

    [RelayCommand]
    private void LineSpacing(string? value)
    {
        if (!double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var spacing)) return;
        Canvas.EndTextEdit();
        FormatParagraphs("Interlineado", p => p.LineSpacing = spacing, () => { });
    }

    [RelayCommand]
    private void VerticalAlign(string? where)
    {
        var anchor = where switch { "middle" => VerticalAnchor.Middle, "bottom" => VerticalAnchor.Bottom, _ => VerticalAnchor.Top };
        FormatBodies("Alineación vertical", b => b.Anchor = anchor);
    }

    // ─────────────────────────────── Dibujo ───────────────────────────────

    public static IReadOnlyList<ShapeChoice> ShapeGallery { get; } =
        Enum.GetValues<ShapeGeometry>().Select(g => new ShapeChoice(g.ToString(), SlideFactory.GeometryName(g), ShapeGeometries.Build(g, 16, g is ShapeGeometry.Line or ShapeGeometry.Arrow ? 16 : 14))).ToList();

    public static IReadOnlyList<string> DurationTexts { get; } = Durations.Select(d => d.Text).ToList();

    [RelayCommand]
    private void InsertShapeKind(string? geometry)
    {
        Canvas.EndTextEdit();
        if (geometry == "textbox")
        {
            Canvas.InsertShape = null;
            Canvas.InsertTextBox = true;
        }
        else if (Enum.TryParse<ShapeGeometry>(geometry, out var g))
        {
            Canvas.InsertTextBox = false;
            Canvas.InsertShape = g;
        }
        else return;
        InsertingShape = true;
        Canvas.Focus();
    }

    private List<SlideElement> Targets() => Canvas.Selection.ToList();

    [RelayCommand]
    private void ShapeFill(ColorOption? option)
    {
        var targets = Targets().OfType<ShapeElement>().Where(s => !s.IsLine).ToList();
        var tables = Targets().OfType<TableElement>().ToList();
        if (targets.Count == 0 && tables.Count == 0) return;
        Commit("Relleno", () =>
        {
            foreach (var s in targets) s.Fill = option?.Value;
            foreach (var t in tables)
                if (option?.Value is { } accent && accent.StartsWith("accent", StringComparison.Ordinal)) t.Accent = accent;
                else foreach (var c in t.Rows.SelectMany(r => r)) c.Fill = option?.Value;
        });
    }

    [RelayCommand]
    private void ShapeOutline(ColorOption? option)
    {
        var targets = Targets().OfType<ShapeElement>().ToList();
        if (targets.Count == 0) return;
        Commit("Contorno", () =>
        {
            foreach (var s in targets) s.LineColor = option?.Value ?? (s.IsLine ? s.LineColor : null);
        });
    }

    [RelayCommand]
    private void OutlineWidth(string? width)
    {
        if (!double.TryParse(width, NumberStyles.Float, CultureInfo.InvariantCulture, out var w)) return;
        var targets = Targets().OfType<ShapeElement>().ToList();
        if (targets.Count == 0) return;
        Commit("Grosor del contorno", () =>
        {
            foreach (var s in targets)
            {
                s.LineWidth = w;
                s.LineColor ??= "tx1";
            }
        });
    }

    [RelayCommand]
    private void Arrange(string? action)
    {
        Canvas.EndTextEdit();
        var slide = CurrentSlide;
        var selected = Targets();
        if (selected.Count == 0) return;
        var ordered = slide.Elements.Where(selected.Contains).ToList();
        switch (action)
        {
            case "front":
                Commit("Traer al frente", () => { foreach (var e in ordered) { slide.Elements.Remove(e); slide.Elements.Add(e); } });
                break;
            case "back":
                Commit("Enviar al fondo", () => { for (var i = ordered.Count - 1; i >= 0; i--) { slide.Elements.Remove(ordered[i]); slide.Elements.Insert(0, ordered[i]); } });
                break;
            case "forward":
                Commit("Traer adelante", () =>
                {
                    for (var i = ordered.Count - 1; i >= 0; i--)
                    {
                        var idx = slide.Elements.IndexOf(ordered[i]);
                        if (idx < slide.Elements.Count - 1 && !selected.Contains(slide.Elements[idx + 1])) (slide.Elements[idx], slide.Elements[idx + 1]) = (slide.Elements[idx + 1], slide.Elements[idx]);
                    }
                });
                break;
            case "backward":
                Commit("Enviar atrás", () =>
                {
                    foreach (var e in ordered)
                    {
                        var idx = slide.Elements.IndexOf(e);
                        if (idx > 0 && !selected.Contains(slide.Elements[idx - 1])) (slide.Elements[idx], slide.Elements[idx - 1]) = (slide.Elements[idx - 1], slide.Elements[idx]);
                    }
                });
                break;
            case "group":
                Group();
                break;
            case "ungroup":
                Ungroup();
                break;
            case "left" or "hcenter" or "right" or "top" or "vmiddle" or "bottom":
                AlignObjects(action, ordered);
                break;
            case "hdistribute" or "vdistribute":
                Distribute(action == "hdistribute", ordered);
                break;
            case "rotate90":
                Commit("Girar 90°", () => { foreach (var e in ordered) e.Rotation = (e.Rotation + 90) % 360; });
                break;
            case "fliph":
                Commit("Voltear horizontalmente", () => { foreach (var e in ordered) e.FlipH = !e.FlipH; });
                break;
            case "flipv":
                Commit("Voltear verticalmente", () => { foreach (var e in ordered) e.FlipV = !e.FlipV; });
                break;
        }
    }

    private void AlignObjects(string action, List<SlideElement> items)
    {
        Rect area;
        if (items.Count == 1) area = new Rect(0, 0, Presentation.SlideWidth, Presentation.SlideHeight);
        else
        {
            area = new Rect(items[0].X, items[0].Y, items[0].Width, items[0].Height);
            foreach (var e in items.Skip(1)) area.Union(new Rect(e.X, e.Y, e.Width, e.Height));
        }
        Commit("Alinear objetos", () =>
        {
            foreach (var e in items)
            {
                double dx = 0, dy = 0;
                switch (action)
                {
                    case "left": dx = area.Left - e.X; break;
                    case "hcenter": dx = area.Left + area.Width / 2 - (e.X + e.Width / 2); break;
                    case "right": dx = area.Right - e.Right; break;
                    case "top": dy = area.Top - e.Y; break;
                    case "vmiddle": dy = area.Top + area.Height / 2 - (e.Y + e.Height / 2); break;
                    case "bottom": dy = area.Bottom - e.Bottom; break;
                }
                e.Offset(dx, dy);
            }
        });
    }

    private void Distribute(bool horizontal, List<SlideElement> items)
    {
        if (items.Count < 3)
        {
            DialogBuilder.Info(Owner, "Seleccione al menos tres objetos para distribuirlos.", "NovaSlides");
            return;
        }
        var sorted = horizontal ? items.OrderBy(e => e.X).ToList() : items.OrderBy(e => e.Y).ToList();
        var start = horizontal ? sorted[0].X : sorted[0].Y;
        var end = horizontal ? sorted[^1].Right : sorted[^1].Bottom;
        var total = sorted.Sum(e => horizontal ? e.Width : e.Height);
        var gap = (end - start - total) / (sorted.Count - 1);
        Commit("Distribuir", () =>
        {
            var pos = start;
            foreach (var e in sorted)
            {
                if (horizontal) e.Offset(pos - e.X, 0);
                else e.Offset(0, pos - e.Y);
                pos += (horizontal ? e.Width : e.Height) + gap;
            }
        });
    }

    private void Group()
    {
        var slide = CurrentSlide;
        var items = slide.Elements.Where(Canvas.Selection.Contains).ToList();
        if (items.Count < 2) return;
        var group = new GroupElement { Name = "Grupo" };
        Commit("Agrupar", () =>
        {
            var index = items.Max(e => slide.Elements.IndexOf(e)) - items.Count + 1;
            foreach (var e in items) slide.Elements.Remove(e);
            group.Children.AddRange(items);
            group.FitToChildren();
            group.Id = slide.NextElementId();
            slide.Elements.Insert(Math.Clamp(index, 0, slide.Elements.Count), group);
            // Las animaciones de los objetos agrupados se eliminan (como en PowerPoint).
            var grouped = new HashSet<int>(items.SelectMany(i => new[] { i }.Concat(i is GroupElement g ? g.Children : Enumerable.Empty<SlideElement>())).Select(i => i.Id));
            slide.Animations.RemoveAll(a => grouped.Contains(a.ElementId));
        });
        Canvas.Refresh();
        Canvas.Select(new[] { group });
    }

    private void Ungroup()
    {
        var slide = CurrentSlide;
        var groups = Canvas.Selection.OfType<GroupElement>().ToList();
        if (groups.Count == 0) return;
        var children = groups.SelectMany(g => g.Children).ToList();
        Commit("Desagrupar", () =>
        {
            foreach (var g in groups)
            {
                var index = slide.Elements.IndexOf(g);
                slide.Elements.RemoveAt(index);
                slide.Elements.InsertRange(index, g.Children);
                slide.Animations.RemoveAll(a => a.ElementId == g.Id);
            }
            slide.EnsureIds();
        });
        Canvas.Refresh();
        Canvas.Select(children);
    }

    // ─────────────────────────────── Portapapeles ───────────────────────────────

    [RelayCommand]
    private void Copy(string? mode)
    {
        if (Canvas.IsEditingText)
        {
            if (mode == "cut") Canvas.Editor.Cut();
            else Canvas.Editor.Copy();
            return;
        }
        var items = CurrentSlide.Elements.Where(Canvas.Selection.Contains).ToList();
        if (items.Count == 0) return;
        _clipElements = items.Select(e => e.Clone()).ToList();
        _clipToken = Guid.NewGuid().ToString("N");
        _pasteCount = 0;
        try
        {
            var data = new DataObject();
            data.SetData(ClipboardFormat, _clipToken);
            var text = string.Join(Environment.NewLine, items.SelectMany(TextTargets).Select(t => t.Body.PlainText.Replace('\v', '\n')).Where(t => t.Length > 0));
            if (text.Length > 0) data.SetText(text);
            if (items.Count == 1 && items[0] is PictureElement pic && SlideRenderer.Image(pic.Data) is BitmapSource bmp) data.SetImage(bmp);
            Clipboard.SetDataObject(data, true);
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // Portapapeles ocupado por otra aplicación: la copia interna sigue disponible.
        }
        if (mode == "cut") DeleteSelection("Cortar");
    }

    [RelayCommand]
    private void Paste()
    {
        if (Canvas.IsEditingText)
        {
            Canvas.Editor.Paste();
            return;
        }
        var slide = CurrentSlide;
        IDataObject? data = null;
        try { data = Clipboard.GetDataObject(); }
        catch (System.Runtime.InteropServices.COMException) { }

        if (_clipElements.Count > 0 && (data is null || data.GetDataPresent(ClipboardFormat) && data.GetData(ClipboardFormat) as string == _clipToken))
        {
            _pasteCount++;
            var copies = _clipElements.Select(e => e.Clone()).ToList();
            var offset = slide.AllElements().Any(e => copies.Any(c => Math.Abs(c.X - e.X) < 0.5 && Math.Abs(c.Y - e.Y) < 0.5)) ? 12 * _pasteCount : 0;
            Commit("Pegar", () =>
            {
                foreach (var c in copies)
                {
                    c.Offset(offset, offset);
                    ReassignIds(slide, c);
                    slide.Elements.Add(c);
                }
            });
            Canvas.Refresh();
            Canvas.Select(copies);
            return;
        }
        if (data?.GetDataPresent(DataFormats.Bitmap) == true && Clipboard.GetImage() is { } image)
        {
            InsertPictureBytes(SlideImages.Png(image), "image/png", "Imagen pegada");
            return;
        }
        if (data?.GetDataPresent(DataFormats.UnicodeText) == true && Clipboard.GetText() is { Length: > 0 } text)
        {
            var box = SlideFactory.TextBox(Presentation.SlideWidth * 0.15, Presentation.SlideHeight * 0.35, Presentation.SlideWidth * 0.7, 80, text.Replace("\r\n", "\n"));
            AddElement("Pegar texto", box);
        }
    }

    private static void ReassignIds(Slide slide, SlideElement element)
    {
        var next = slide.NextElementId();
        void Assign(SlideElement e)
        {
            e.Id = next++;
            if (e is GroupElement g)
                foreach (var c in g.Children) Assign(c);
        }
        Assign(element);
    }

    private void DeleteSelection(string description)
    {
        var slide = CurrentSlide;
        var items = Canvas.Selection.ToList();
        if (items.Count == 0) return;
        Commit(description, () =>
        {
            foreach (var e in items) slide.Elements.Remove(e);
            var remaining = slide.AllElements().Select(e => e.Id).ToHashSet();
            slide.Animations.RemoveAll(a => !remaining.Contains(a.ElementId));
        });
        Canvas.ClearSelection();
    }

    [RelayCommand]
    private void DuplicateObjects()
    {
        var slide = CurrentSlide;
        var items = slide.Elements.Where(Canvas.Selection.Contains).ToList();
        if (items.Count == 0)
        {
            DuplicateSlide(); // sin nada seleccionado, como PowerPoint: se duplica la diapositiva
            return;
        }
        var copies = items.Select(e => e.Clone()).ToList();
        Commit("Duplicar", () =>
        {
            foreach (var c in copies)
            {
                c.Offset(12, 12);
                if (c is ShapeElement s) { s.Role = PlaceholderRole.None; s.PlaceholderIndex = 0; }
                ReassignIds(slide, c);
                slide.Elements.Add(c);
            }
        });
        Canvas.Refresh();
        Canvas.Select(copies);
    }

    public void ExecuteKeyCommand(string command)
    {
        switch (command)
        {
            case "delete": DeleteSelection("Eliminar"); break;
            case "copy": Copy(null); break;
            case "cut": Copy("cut"); break;
            case "paste": Paste(); break;
            case "duplicate": DuplicateObjects(); break;
            case "selectall": Canvas.SelectAll(); break;
            case "group": Group(); break;
            case "ungroup": Ungroup(); break;
            case "bold": Bold(); break;
            case "italic": Italic(); break;
            case "underline": Underline(); break;
            case "center": Align("center"); break;
            case "left": Align("left"); break;
            case "right": Align("right"); break;
            case "grow": GrowFont("1"); break;
            case "shrink": GrowFont("-1"); break;
            case "nextslide": GoTo(CurrentIndex + 1); break;
            case "prevslide": GoTo(CurrentIndex - 1); break;
        }
    }

    public ContextMenu? BuildContextMenu(SlideElement? element)
    {
        var menu = new ContextMenu();
        MenuItem Item(string header, Action action, string? gesture = null, bool enabled = true)
        {
            var item = new MenuItem { Header = header, InputGestureText = gesture ?? "", IsEnabled = enabled };
            item.Click += (_, _) => action();
            menu.Items.Add(item);
            return item;
        }
        if (element is not null)
        {
            Item("Cortar", () => Copy("cut"), "Ctrl+X");
            Item("Copiar", () => Copy(null), "Ctrl+C");
        }
        Item("Pegar", Paste, "Ctrl+V");
        if (element is null)
        {
            menu.Items.Add(new Separator());
            Item("Nueva diapositiva", () => NewSlide(null));
            Item("Formato del fondo…", () => BackgroundColor(null));
            return menu;
        }
        Item("Duplicar", DuplicateObjects, "Ctrl+D");
        Item("Eliminar", () => DeleteSelection("Eliminar"), "Supr");
        menu.Items.Add(new Separator());
        if (element is ShapeElement { IsLine: false } shape) Item("Editar texto", () => Canvas.BeginTextEdit(shape), "F2");
        if (element is ChartElement chart) Item("Editar datos del gráfico…", () => EditChart(chart));
        if (element is TableElement table)
        {
            Item("Insertar fila debajo", () => Commit("Insertar fila", () => table.InsertRow(table.RowCount)));
            Item("Insertar columna a la derecha", () => Commit("Insertar columna", () => table.InsertColumn(table.ColumnCount)));
            Item("Eliminar última fila", () => Commit("Eliminar fila", () => table.DeleteRow(table.RowCount - 1)), enabled: table.RowCount > 1);
            Item("Eliminar última columna", () => Commit("Eliminar columna", () => table.DeleteColumn(table.ColumnCount - 1)), enabled: table.ColumnCount > 1);
            Item(table.HeaderRow ? "Quitar fila de encabezado" : "Usar fila de encabezado", () => Commit("Fila de encabezado", () => table.HeaderRow = !table.HeaderRow));
            Item(table.BandedRows ? "Quitar filas con bandas" : "Filas con bandas", () => Commit("Filas con bandas", () => table.BandedRows = !table.BandedRows));
        }
        if (element is MediaElement media) Item("Reproducir…", () => PlayMedia(media));
        if (element is PictureElement or MediaElement) Item("Texto alternativo…", () => AltText(element));
        menu.Items.Add(new Separator());
        Item("Traer al frente", () => Arrange("front"));
        Item("Enviar al fondo", () => Arrange("back"));
        if (Canvas.Selection.Count > 1) Item("Agrupar", Group, "Ctrl+G");
        if (element is GroupElement) Item("Desagrupar", Ungroup, "Ctrl+Mayús+G");
        menu.Items.Add(new Separator());
        Item("Agregar animación: Desvanecer", () => SetAnimation(nameof(AnimationEffect.Fade)));
        return menu;
    }

    private void AltText(SlideElement element)
    {
        var current = element is PictureElement p ? p.Description ?? "" : element.Name;
        var text = DialogBuilder.Prompt(Owner, "Texto alternativo", "Descripción:", current);
        if (text is null) return;
        Commit("Texto alternativo", () =>
        {
            if (element is PictureElement pic) pic.Description = text;
            else element.Name = text;
        });
    }

    // ─────────────────────────────── Insertar ───────────────────────────────

    private Window? Owner => Window.GetWindow(Canvas);

    private void AddElement(string description, SlideElement element)
    {
        Canvas.EndTextEdit();
        var slide = CurrentSlide;
        Commit(description, () =>
        {
            element.Id = slide.NextElementId();
            slide.Elements.Add(element);
        });
        Canvas.Refresh();
        Canvas.Select(new[] { element });
    }

    [RelayCommand]
    private void InsertTable()
    {
        var b = new DialogBuilder(Owner, "Insertar tabla", 360, 150);
        var cols = b.Row("Columnas:", DialogBuilder.Box("4"));
        var rows = b.Row("Filas:", DialogBuilder.Box("3"));
        if (!b.Show(() => DialogBuilder.Number(cols) is >= 1 and <= 20 && DialogBuilder.Number(rows) is >= 1 and <= 40)) return;
        var c = (int)DialogBuilder.Number(cols)!.Value;
        var r = (int)DialogBuilder.Number(rows)!.Value;
        var width = Math.Min(Presentation.SlideWidth * 0.86, c * 180);
        var rowHeight = Math.Min(40, Presentation.SlideHeight * 0.7 / r);
        var table = TableElement.Create(r, c, (Presentation.SlideWidth - width) / 2, Presentation.SlideHeight * 0.25, width, rowHeight);
        table.Name = "Tabla";
        foreach (var run in table.Rows.SelectMany(x => x).SelectMany(cell => cell.Text.Paragraphs)) run.Runs.Add(new TextRun { Size = 18 });
        AddElement("Insertar tabla", table);
    }

    [RelayCommand]
    private void InsertPicture()
    {
        var dialog = new OpenFileDialog
        {
            Title = "Insertar imagen",
            Filter = "Imágenes|*.png;*.jpg;*.jpeg;*.gif;*.bmp;*.tif;*.tiff|Todos los archivos|*.*",
            Multiselect = true,
        };
        if (dialog.ShowDialog(Owner) != true) return;
        foreach (var file in dialog.FileNames)
        {
            try
            {
                var bytes = File.ReadAllBytes(file);
                InsertPictureBytes(bytes, ContentTypeOf(file), Path.GetFileNameWithoutExtension(file));
            }
            catch (IOException ex)
            {
                DialogBuilder.Error(Owner, $"No se pudo leer «{Path.GetFileName(file)}».\n\n{ex.Message}", "NovaSlides");
            }
        }
    }

    public static string ContentTypeOf(string file) => Path.GetExtension(file).ToLowerInvariant() switch
    {
        ".jpg" or ".jpeg" => "image/jpeg",
        ".gif" => "image/gif",
        ".bmp" => "image/bmp",
        ".tif" or ".tiff" => "image/tiff",
        ".mp4" or ".m4v" => "video/mp4",
        ".wmv" => "video/x-ms-wmv",
        ".avi" => "video/x-msvideo",
        ".mov" => "video/quicktime",
        ".mp3" => "audio/mpeg",
        ".wav" => "audio/wav",
        ".m4a" => "audio/mp4",
        ".wma" => "audio/x-ms-wma",
        _ => "image/png",
    };

    public void InsertPictureBytes(byte[] bytes, string contentType, string name)
    {
        if (SlideRenderer.Image(bytes) is not BitmapSource bmp)
        {
            DialogBuilder.Error(Owner, "El archivo no es una imagen compatible.", "NovaSlides");
            return;
        }
        var maxW = Presentation.SlideWidth * 0.6;
        var maxH = Presentation.SlideHeight * 0.6;
        var w = bmp.Width;
        var h = bmp.Height;
        var scale = Math.Min(1, Math.Min(maxW / w, maxH / h));
        w *= scale;
        h *= scale;
        var pic = new PictureElement { Data = bytes, ContentType = contentType, Name = name, X = (Presentation.SlideWidth - w) / 2, Y = (Presentation.SlideHeight - h) / 2, Width = w, Height = h };
        AddElement("Insertar imagen", pic);
    }

    [RelayCommand]
    private void InsertIcon()
    {
        var accent = Presentation.Theme.Resolve("accent1");
        var choice = IconPickerWindow.Pick(Owner, Presentation.Theme);
        if (choice is not var (glyph, name, color)) return;
        var size = 128.0;
        var pic = new PictureElement
        {
            Data = SlideImages.Icon(glyph, Presentation.Theme.Resolve(color, accent)), ContentType = "image/png", Name = "Icono " + name, Description = name,
            X = (Presentation.SlideWidth - size) / 2, Y = (Presentation.SlideHeight - size) / 2, Width = size, Height = size,
        };
        AddElement("Insertar icono", pic);
    }

    [RelayCommand]
    private void InsertChart(string? kind)
    {
        var chartKind = Enum.TryParse<ChartKind>(kind, out var k) ? k : ChartKind.Column;
        var w = Presentation.SlideWidth * 0.66;
        var h = Presentation.SlideHeight * 0.6;
        var chart = ChartElement.CreateSample((Presentation.SlideWidth - w) / 2, Presentation.SlideHeight * 0.25, w, h);
        chart.Kind = chartKind;
        chart.Name = "Gráfico";
        if (chartKind == ChartKind.Pie) chart.Series.RemoveAt(1);
        AddElement("Insertar gráfico", chart);
        EditChart(chart);
    }

    public void EditChart(ChartElement chart)
    {
        var edited = ChartDataWindow.Edit(Owner, chart);
        if (edited is null) return;
        Commit("Editar gráfico", () =>
        {
            chart.Kind = edited.Kind;
            chart.Title = edited.Title;
            chart.ShowLegend = edited.ShowLegend;
            chart.Categories = edited.Categories;
            chart.Series = edited.Series;
        });
    }

    [RelayCommand]
    private void InsertMedia(string? kind)
    {
        if (IsMasterView)
        {
            DialogBuilder.Info(Owner, "El patrón no admite video ni audio. Insértelo en una diapositiva.");
            return;
        }
        var video = kind != "audio";
        var dialog = new OpenFileDialog
        {
            Title = video ? "Insertar video" : "Insertar audio",
            Filter = video ? "Videos|*.mp4;*.m4v;*.wmv;*.avi;*.mov" : "Audio|*.mp3;*.wav;*.m4a;*.wma",
        };
        if (dialog.ShowDialog(Owner) != true) return;
        var info = new FileInfo(dialog.FileName);
        if (info.Length > 50L * 1024 * 1024 &&
            !DialogBuilder.Confirm(Owner, $"El archivo pesa {info.Length / (1024 * 1024)} MB. Se incrusta dentro de la presentación, así que el archivo y las copias de recuperación serán más grandes y más lentas de guardar.\n\n¿Insertarlo de todos modos?", "NovaSlides"))
            return;
        byte[] bytes;
        try { bytes = File.ReadAllBytes(dialog.FileName); }
        catch (IOException ex)
        {
            DialogBuilder.Error(Owner, ex.Message, "NovaSlides");
            return;
        }
        var name = Path.GetFileName(dialog.FileName);
        var accent = Presentation.Theme.Resolve("accent1");
        var w = video ? 480.0 : 72;
        var h = video ? 270.0 : 72;
        var media = new MediaElement
        {
            Kind = video ? MediaKind.Video : MediaKind.Audio,
            Data = bytes,
            ContentType = ContentTypeOf(dialog.FileName),
            FileName = name,
            Poster = SlideImages.MediaPoster(video ? MediaKind.Video : MediaKind.Audio, name, accent),
            Name = name,
            X = (Presentation.SlideWidth - w) / 2,
            Y = (Presentation.SlideHeight - h) / 2,
            Width = w,
            Height = h,
        };
        AddElement(video ? "Insertar video" : "Insertar audio", media);
    }

    private void PlayMedia(MediaElement media) => MediaPreviewWindow.Show(Owner, media);

    // ─────────────────────────────── Diseño ───────────────────────────────

    [RelayCommand]
    private void ApplyTheme(ThemeCard? card)
    {
        if (card is null) return;
        Canvas.EndTextEdit();
        Commit("Tema " + card.Name, () => Presentation.Theme = card.Theme);
    }

    [RelayCommand]
    private void SlideSize(string? ratio)
    {
        var (w, h) = ratio == "4:3" ? (720.0, 540.0) : (960.0, 540.0);
        if (Math.Abs(Presentation.SlideWidth - w) < 0.5 && Math.Abs(Presentation.SlideHeight - h) < 0.5) return;
        Canvas.EndTextEdit();
        Commit("Tamaño de diapositiva", () =>
        {
            var sx = w / Presentation.SlideWidth;
            var sy = h / Presentation.SlideHeight;
            var s = Math.Min(sx, sy);
            foreach (var slide in Presentation.Slides.Append(Presentation.Master))
            foreach (var e in slide.Elements)
            {
                // Se escala uniformemente y se centra para no deformar imágenes ni texto.
                var nx = e.X * s + (w - Presentation.SlideWidth * s) / 2;
                var ny = e.Y * s + (h - Presentation.SlideHeight * s) / 2;
                e.SetBounds(nx, ny, e.Width * s, e.Height * s);
            }
            Presentation.SlideWidth = w;
            Presentation.SlideHeight = h;
        });
        Canvas.ZoomToFit();
    }

    [RelayCommand]
    private void BackgroundColor(ColorOption? option)
    {
        if (option is null)
        {
            var choice = DialogBuilder.Combo(new[] { (null as string, "Fondo del tema") }.Concat(ColorOptions.Select(c => (c.Value, c.Name))), CurrentSlide.Background);
            var b = new DialogBuilder(Owner, "Formato del fondo", 400, 120);
            b.Row("Color:", choice);
            var all = b.Row("", new CheckBox { Content = "Aplicar a todas las diapositivas" });
            if (!b.Show()) return;
            var value = choice.SelectedValue as string;
            var targets = all.IsChecked == true ? Presentation.Slides.ToList() : new List<Slide> { CurrentSlide };
            Commit("Fondo", () => { foreach (var s in targets) s.Background = value; });
            if (all.IsChecked == true) RebuildThumbs();
            return;
        }
        var slide = CurrentSlide;
        Commit("Fondo", () => slide.Background = option.Value is "bg1" ? null : option.Value);
    }

    // ─────────────────────────────── Patrón ───────────────────────────────

    [RelayCommand]
    private void ToggleMaster()
    {
        CommitPendingEdits();
        IsSorterView = false;
        IsMasterView = !IsMasterView;
        ShowCurrent();
    }

    [RelayCommand]
    private void ToggleMasterShapes()
    {
        if (IsMasterView) return;
        Canvas.EndTextEdit();
        var slide = CurrentSlide;
        Commit("Gráficos de fondo", () => slide.HideMasterShapes = !slide.HideMasterShapes);
    }

    [RelayCommand]
    private void EditFooter()
    {
        Canvas.EndTextEdit();
        if (MasterDialogs.EditFooter(Owner, Presentation.Footer) is { } footer && footer != Presentation.Footer)
        {
            Commit("Pie de página", () => Presentation.Footer = footer);
            RebuildThumbs();
        }
    }

    [RelayCommand]
    private void CustomizeTheme()
    {
        Canvas.EndTextEdit();
        if (MasterDialogs.EditTheme(Owner, Presentation.Theme) is { } theme && theme != Presentation.Theme)
            Commit("Personalizar tema", () => Presentation.Theme = theme);
    }

    [RelayCommand]
    private void ResetBackground()
    {
        var slide = CurrentSlide;
        Commit("Restablecer fondo", () => slide.Background = null);
    }

    // ─────────────────────────────── Transiciones ───────────────────────────────

    [ObservableProperty] private string _currentTransition = "None";
    [ObservableProperty] private string _transitionDuration = "0,75 s";
    [ObservableProperty] private bool _advanceOnClick = true;
    [ObservableProperty] private bool _advanceAfter;
    [ObservableProperty] private string _advanceSeconds = "5";

    private void RefreshSlideState()
    {
        if (CurrentIndex < 0 || CurrentIndex >= Presentation.Slides.Count) return;
        _loadingState = true;
        var t = CurrentSlide.Transition;
        CurrentTransition = t.Kind.ToString();
        TransitionDuration = DurationText(t.DurationMs);
        AdvanceOnClick = t.AdvanceOnClick;
        AdvanceAfter = t.AdvanceAfterMs is not null;
        AdvanceSeconds = ((t.AdvanceAfterMs ?? 5000) / 1000).ToString("0.#", CultureInfo.CurrentCulture);
        IsSlideHidden = CurrentSlide.Hidden;
        _loadingState = false;
        RefreshAnimationList();
        RefreshAnimationState();
    }

    [ObservableProperty] private bool _isSlideHidden;

    private static string DurationText(double ms) => Durations.OrderBy(d => Math.Abs(d.Value - ms)).First().Text;

    private static double DurationValue(string? text) => Durations.FirstOrDefault(d => d.Text == text).Value is var v and > 0 ? v : 500;

    [RelayCommand]
    private void SetTransition(string? kind)
    {
        if (!Enum.TryParse<TransitionKind>(kind, out var k)) return;
        var slide = CurrentSlide;
        Commit("Transición", () => slide.Transition.Kind = k);
        if (k != TransitionKind.None) PreviewTransition();
    }

    [RelayCommand]
    private void TransitionDirectionSet(string? direction)
    {
        if (!Enum.TryParse<TransitionDirection>(direction, out var d)) return;
        var slide = CurrentSlide;
        Commit("Opciones de efecto", () => slide.Transition.Direction = d);
    }

    partial void OnTransitionDurationChanged(string value)
    {
        if (_loadingState) return;
        var slide = CurrentSlide;
        var ms = DurationValue(value);
        Commit("Duración de la transición", () => slide.Transition.DurationMs = ms);
    }

    partial void OnAdvanceOnClickChanged(bool value)
    {
        if (_loadingState) return;
        var slide = CurrentSlide;
        Commit("Avance de diapositiva", () => slide.Transition.AdvanceOnClick = value);
    }

    partial void OnAdvanceAfterChanged(bool value) => ApplyAdvanceAfter();

    partial void OnAdvanceSecondsChanged(string value) => ApplyAdvanceAfter();

    private void ApplyAdvanceAfter()
    {
        if (_loadingState) return;
        var slide = CurrentSlide;
        double? ms = AdvanceAfter && double.TryParse(AdvanceSeconds.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var s) && s >= 0 ? s * 1000 : null;
        if (AdvanceAfter && ms is null) return;
        Commit("Avance automático", () => slide.Transition.AdvanceAfterMs = ms);
    }

    [RelayCommand]
    private void ApplyTransitionToAll()
    {
        var source = CurrentSlide.Transition.Clone();
        Commit("Aplicar transición a todas", () => { foreach (var s in Presentation.Slides) s.Transition = source.Clone(); });
        RebuildThumbs();
    }

    [RelayCommand]
    private void PreviewTransition()
    {
        Canvas.EndTextEdit();
        if (Canvas.Parent is not Panel) return;
        var previous = CurrentIndex > 0 ? Presentation.Slides[CurrentIndex - 1] : null;
        PreviewOverlay.PlayTransition(Canvas, Presentation, previous, CurrentSlide);
    }

    // ─────────────────────────────── Animaciones ───────────────────────────────

    [ObservableProperty] private string _currentAnimation = "None";
    [ObservableProperty] private string _animationTriggerText = "Al hacer clic";
    [ObservableProperty] private string _animationDuration = "0,5 s";
    [ObservableProperty] private string _animationDelay = "0";
    [ObservableProperty] private AnimationItem? _selectedAnimation;

    public static IReadOnlyList<string> AnimationTriggers { get; } = new[] { "Al hacer clic", "Con la anterior", "Después de la anterior" };

    public static string EffectName(AnimationEffect effect) => effect switch
    {
        AnimationEffect.Appear => "Aparecer",
        AnimationEffect.Fade => "Desvanecer",
        AnimationEffect.FlyIn => "Desplazar hacia arriba",
        AnimationEffect.Wipe => "Barrido",
        _ => "Zoom",
    };

    private SlideAnimation? AnimationOf(SlideElement e) => CurrentSlide.Animations.FirstOrDefault(a => a.ElementId == e.Id);

    private void RefreshAnimationList()
    {
        AnimationItems.Clear();
        var slide = CurrentSlide;
        var order = 0;
        foreach (var a in slide.Animations)
        {
            if (a.Trigger == AnimationTrigger.OnClick || order == 0) order++;
            var element = slide.AllElements().FirstOrDefault(e => e.Id == a.ElementId);
            var name = element is null ? "?" : element is ShapeElement s && s.Text.PlainText.Trim() is { Length: > 0 } t ? t.Split('\n')[0] : element.Name;
            if (name.Length > 28) name = name[..28] + "…";
            AnimationItems.Add(new AnimationItem(order, $"{EffectName(a.Effect)}: {name}", a));
        }
    }

    private void RefreshAnimationState()
    {
        _loadingState = true;
        var a = Canvas.Primary is { } e ? AnimationOf(e) : null;
        CurrentAnimation = a?.Effect.ToString() ?? "None";
        AnimationTriggerText = AnimationTriggers[(int)(a?.Trigger ?? AnimationTrigger.OnClick)];
        AnimationDuration = DurationText(a?.DurationMs ?? 500);
        AnimationDelay = ((a?.DelayMs ?? 0) / 1000).ToString("0.##", CultureInfo.CurrentCulture);
        SelectedAnimation = a is null ? null : AnimationItems.FirstOrDefault(i => i.Animation == a);
        _loadingState = false;
    }

    partial void OnSelectedAnimationChanged(AnimationItem? value)
    {
        if (_loadingState || value is null) return;
        var element = CurrentSlide.Elements.FirstOrDefault(e => e.Id == value.Animation.ElementId);
        if (element is not null) Canvas.Select(new[] { element });
    }

    [RelayCommand]
    private void SetAnimation(string? effect)
    {
        var targets = Canvas.Selection.ToList();
        if (targets.Count == 0)
        {
            DialogBuilder.Info(Owner, "Seleccione primero el objeto que quiere animar.", "NovaSlides");
            return;
        }
        var slide = CurrentSlide;
        if (effect == "None")
        {
            Commit("Quitar animación", () => slide.Animations.RemoveAll(a => targets.Any(t => t.Id == a.ElementId)));
            return;
        }
        if (!Enum.TryParse<AnimationEffect>(effect, out var kind)) return;
        Commit("Animación", () =>
        {
            for (var i = 0; i < targets.Count; i++)
            {
                var existing = slide.Animations.FirstOrDefault(a => a.ElementId == targets[i].Id);
                if (existing is not null) existing.Effect = kind;
                else slide.Animations.Add(new SlideAnimation { ElementId = targets[i].Id, Effect = kind, Trigger = i == 0 ? AnimationTrigger.OnClick : AnimationTrigger.WithPrevious });
            }
        });
        PreviewAnimations();
    }

    private void UpdateSelectedAnimations(string description, Action<SlideAnimation> apply)
    {
        if (_loadingState) return;
        var animations = Canvas.Selection.Select(AnimationOf).Where(a => a is not null).Cast<SlideAnimation>().ToList();
        if (animations.Count == 0) return;
        Commit(description, () => { foreach (var a in animations) apply(a); });
    }

    partial void OnAnimationTriggerTextChanged(string value)
    {
        var index = Math.Max(0, AnimationTriggers.ToList().IndexOf(value));
        UpdateSelectedAnimations("Inicio de la animación", a => a.Trigger = (AnimationTrigger)index);
    }

    partial void OnAnimationDurationChanged(string value)
    {
        var ms = DurationValue(value);
        UpdateSelectedAnimations("Duración de la animación", a => a.DurationMs = ms);
    }

    partial void OnAnimationDelayChanged(string value)
    {
        if (!double.TryParse(value.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var s) || s < 0) return;
        UpdateSelectedAnimations("Retraso de la animación", a => a.DelayMs = s * 1000);
    }

    [RelayCommand]
    private void MoveAnimation(string? direction)
    {
        var target = SelectedAnimation?.Animation ?? (Canvas.Primary is { } e ? AnimationOf(e) : null);
        if (target is null) return;
        var slide = CurrentSlide;
        var index = slide.Animations.IndexOf(target);
        var newIndex = index + (direction == "-1" ? -1 : 1);
        if (newIndex < 0 || newIndex >= slide.Animations.Count) return;
        Commit("Reordenar animación", () =>
        {
            slide.Animations.RemoveAt(index);
            slide.Animations.Insert(newIndex, target);
        });
    }

    [RelayCommand]
    private void PreviewAnimations()
    {
        Canvas.EndTextEdit();
        PreviewOverlay.PlayAnimations(Canvas, Presentation, CurrentSlide);
    }

    // ─────────────────────────────── Presentación ───────────────────────────────

    [RelayCommand]
    private void StartShow(string? from)
    {
        CommitPendingEdits();
        var start = from is "current" or "presenter" ? CurrentIndex : 0;
        SlideShowLauncher.Start(Presentation, start, UsePresenterView, rehearse: from == "presenter", Owner, index => GoTo(index));
    }

    [RelayCommand]
    private async Task ExportPng(string? which)
    {
        CommitPendingEdits();
        var baseName = Path.GetFileNameWithoutExtension(_document.DisplayName);
        if (which == "all")
        {
            var dialog = new SaveFileDialog { Title = "Exportar todas las diapositivas como PNG (se crea una carpeta)", FileName = baseName, Filter = "Carpeta de imágenes PNG|*.png" };
            if (dialog.ShowDialog(Owner) != true) return;
            var folder = Path.Combine(Path.GetDirectoryName(dialog.FileName)!, Path.GetFileNameWithoutExtension(dialog.FileName));
            Directory.CreateDirectory(folder);
            for (var i = 0; i < Presentation.Slides.Count; i++)
                await SlideImages.ExportPngAsync(Presentation.Slides[i], Presentation, Path.Combine(folder, $"Diapositiva{i + 1}.png"));
            DialogBuilder.Info(Owner, $"Se exportaron {Presentation.Slides.Count} diapositivas a:\n{folder}", "NovaSlides");
        }
        else
        {
            var dialog = new SaveFileDialog { Title = "Exportar diapositiva como PNG", FileName = $"{baseName} - Diapositiva {CurrentIndex + 1}", Filter = "Imagen PNG|*.png" };
            if (dialog.ShowDialog(Owner) != true) return;
            await SlideImages.ExportPngAsync(CurrentSlide, Presentation, dialog.FileName);
        }
    }

    [RelayCommand]
    private void Print(string? mode)
    {
        CommitPendingEdits();
        var layout = mode switch { "notes" => SlidePrintLayout.Notes, "handouts" => SlidePrintLayout.Handouts, _ => SlidePrintLayout.Slides };
        SlidePrinter.Print(Owner, Presentation, _document.DisplayName, layout);
    }

    [RelayCommand]
    private void PrintPreview(string? mode)
    {
        CommitPendingEdits();
        var layout = mode switch { "notes" => SlidePrintLayout.Notes, "handouts" => SlidePrintLayout.Handouts, _ => SlidePrintLayout.Slides };
        SlidePrinter.Preview(Owner, Presentation, _document.DisplayName, layout);
    }

    // ─────────────────────────────── Revisar, vista ───────────────────────────────

    public bool SpellEnabled
    {
        get => Proofing.SpellCheckEnabled;
        set
        {
            var s = _document.Services.Settings();
            s.SpellCheckEnabled = value;
            _document.Services.SaveSettings(s);
            Canvas.SpellEnabled = value;
            OnPropertyChanged();
        }
    }

    public bool AutoCorrectEnabled
    {
        get => Proofing.AutoCorrectOptions.Enabled;
        set
        {
            var s = _document.Services.Settings();
            s.AutoCorrectEnabled = value;
            _document.Services.SaveSettings(s);
            OnPropertyChanged();
        }
    }

    [RelayCommand]
    private void SpellCheck()
    {
        CommitPendingEdits();
        new SlidesSpellWindow(this) { Owner = Owner }.ShowDialog();
    }

    [RelayCommand]
    private void FindReplace(string? mode)
    {
        CommitPendingEdits();
        var replace = mode == "replace";
        var b = new DialogBuilder(Owner, replace ? "Reemplazar" : "Buscar", 440, 120);
        var find = b.Row("Buscar:", DialogBuilder.Box());
        var with = replace ? b.Row("Reemplazar con:", DialogBuilder.Box()) : null;
        var matchCase = b.Row("", new CheckBox { Content = "Coincidir mayúsculas y minúsculas" });
        b.Note(replace ? "Reemplaza en todas las diapositivas y en las notas. Se deshace con Ctrl+Z." : "Busca en el texto de todas las diapositivas a partir de la actual.");
        if (!b.Show(okText: replace ? "Reemplazar todo" : "Buscar siguiente") || find.Text.Length == 0) return;
        var comparison = matchCase.IsChecked == true ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        if (replace)
        {
            var count = 0;
            Commit("Reemplazar", () =>
            {
                foreach (var slide in Presentation.Slides)
                {
                    foreach (var e in slide.AllElements())
                    foreach (var (body, _, _) in TextTargets(e))
                    foreach (var p in body.Paragraphs)
                    foreach (var r in p.Runs)
                    {
                        var n = CountOf(r.Text, find.Text, comparison);
                        if (n == 0) continue;
                        count += n;
                        r.Text = ReplaceAll(r.Text, find.Text, with!.Text, comparison);
                    }
                    var notes = CountOf(slide.Notes, find.Text, comparison);
                    if (notes > 0)
                    {
                        count += notes;
                        slide.Notes = ReplaceAll(slide.Notes, find.Text, with!.Text, comparison);
                    }
                }
            });
            if (count == 0) _document.Undo.Undo();
            RebuildThumbs();
            OnCurrentIndexChanged(CurrentIndex);
            DialogBuilder.Info(Owner, count == 0 ? $"No se encontró «{find.Text}»." : $"Se hicieron {count} reemplazos.", "NovaSlides");
            return;
        }
        for (var step = 1; step <= Presentation.Slides.Count; step++)
        {
            var index = (CurrentIndex + step) % Presentation.Slides.Count;
            if (step == Presentation.Slides.Count) index = CurrentIndex;
            var slide = Presentation.Slides[index];
            var hit = slide.Elements.FirstOrDefault(e => TextTargets(e).Any(t => t.Body.PlainText.Contains(find.Text, comparison)));
            if (hit is null) continue;
            GoTo(index);
            Canvas.Select(new[] { hit });
            return;
        }
        DialogBuilder.Info(Owner, $"No se encontró «{find.Text}».", "NovaSlides");
    }

    private static int CountOf(string text, string find, StringComparison comparison)
    {
        var count = 0;
        for (var i = text.IndexOf(find, comparison); i >= 0; i = text.IndexOf(find, i + find.Length, comparison)) count++;
        return count;
    }

    private static string ReplaceAll(string text, string find, string with, StringComparison comparison)
    {
        var sb = new System.Text.StringBuilder();
        var last = 0;
        for (var i = text.IndexOf(find, comparison); i >= 0; i = text.IndexOf(find, i + find.Length, comparison))
        {
            sb.Append(text, last, i - last).Append(with);
            last = i + find.Length;
        }
        return sb.Append(text, last, text.Length - last).ToString();
    }

    public string ZoomText => $"{Math.Round(Canvas.Zoom * 100)} %";

    [RelayCommand]
    private void ZoomFit() => Canvas.ZoomToFit();

    [ObservableProperty] private bool _showGrid;

    partial void OnShowGridChanged(bool value) => Canvas.ShowGrid = value;

    [RelayCommand]
    private void SetView(string? view)
    {
        IsSorterView = view == "sorter";
        RebuildThumbs();
    }

    /// <summary>Pestaña «IA»: pide al shell que abra el asistente con una tarea.</summary>
    [RelayCommand]
    private void Assistant(string? action) => NovaOffice.Core.Modules.AssistantRequests.Request(_document, action ?? "panel");
}
