using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using NovaOffice.Proofing;
using NovaOffice.Slides.ViewModels;

namespace NovaOffice.Slides.Views;

public partial class SlidesView : UserControl
{
    private readonly SlidesDocument _document;
    private Point _dragStart;
    private int _dragIndex = -1;
    private bool _applyingAutoCorrect;

    public SlidesView(SlidesDocument document)
    {
        _document = document;
        InitializeComponent();
        ViewModel = new SlidesViewModel(document, Editor);
        DataContext = ViewModel;
        StatusBar = BuildStatusBar();

        void Key(Key key, ModifierKeys modifiers, ICommand command, object? parameter = null) =>
            InputBindings.Add(new KeyBinding(command, key, modifiers) { CommandParameter = parameter });
        Key(System.Windows.Input.Key.F5, ModifierKeys.None, ViewModel.StartShowCommand, "begin");
        Key(System.Windows.Input.Key.F5, ModifierKeys.Shift, ViewModel.StartShowCommand, "current");
        Key(System.Windows.Input.Key.F5, ModifierKeys.Alt, ViewModel.StartShowCommand, "presenter");
        Key(System.Windows.Input.Key.M, ModifierKeys.Control, ViewModel.NewSlideCommand);
        Key(System.Windows.Input.Key.P, ModifierKeys.Control, ViewModel.PrintCommand, "slides");
        Key(System.Windows.Input.Key.F7, ModifierKeys.None, ViewModel.SpellCheckCommand);
        Key(System.Windows.Input.Key.F, ModifierKeys.Control, ViewModel.FindReplaceCommand);
        Key(System.Windows.Input.Key.H, ModifierKeys.Control, ViewModel.FindReplaceCommand, "replace");

        ViewModel.PropertyChanged += (_, e) =>
        {
            if (e.PropertyName == nameof(SlidesViewModel.ShowNotes))
                NotesRow.Height = ViewModel.ShowNotes ? new GridLength(96) : new GridLength(0);
            else if (e.PropertyName == nameof(SlidesViewModel.CurrentIndex))
                ThumbList.ScrollIntoView(ThumbList.SelectedItem);
        };
        Loaded += (_, _) => Editor.Focus();
    }

    public SlidesViewModel ViewModel { get; }
    public SlideCanvas Canvas => Editor;
    public FrameworkElement StatusBar { get; }

    // ─────────────────────────────── Miniaturas: arrastrar para reordenar ───────────────────────────────

    private static int IndexAt(ListBox list, DependencyObject? source)
    {
        while (source is not null and not ListBoxItem) source = VisualTreeHelper.GetParent(source);
        return source is ListBoxItem item ? list.ItemContainerGenerator.IndexFromContainer(item) : -1;
    }

    private void OnThumbMouseDown(object sender, MouseButtonEventArgs e)
    {
        _dragStart = e.GetPosition(null);
        _dragIndex = IndexAt((ListBox)sender, e.OriginalSource as DependencyObject);
    }

    private void OnThumbMouseMove(object sender, MouseEventArgs e)
    {
        if (e.LeftButton != MouseButtonState.Pressed || _dragIndex < 0) return;
        var delta = e.GetPosition(null) - _dragStart;
        if (Math.Abs(delta.X) < SystemParameters.MinimumHorizontalDragDistance && Math.Abs(delta.Y) < SystemParameters.MinimumVerticalDragDistance) return;
        var index = _dragIndex;
        _dragIndex = -1;
        DragDrop.DoDragDrop((DependencyObject)sender, new DataObject("NovaSlides.SlideIndex", index), DragDropEffects.Move);
    }

    private void OnThumbDrop(object sender, DragEventArgs e)
    {
        if (e.Data.GetData("NovaSlides.SlideIndex") is not int from) return;
        var list = (ListBox)sender;
        var to = IndexAt(list, e.OriginalSource as DependencyObject);
        if (to < 0) to = ViewModel.Thumbs.Count - 1;
        ViewModel.MoveSlide(from, to);
        e.Handled = true;
    }

    private void OnThumbKeyDown(object sender, KeyEventArgs e)
    {
        var ctrl = Keyboard.Modifiers.HasFlag(ModifierKeys.Control);
        switch (e.Key)
        {
            case System.Windows.Input.Key.Delete:
                ViewModel.DeleteSlideCommand.Execute(null);
                e.Handled = true;
                break;
            case System.Windows.Input.Key.C when ctrl:
                ViewModel.CopySlideCommand.Execute(null);
                e.Handled = true;
                break;
            case System.Windows.Input.Key.V when ctrl:
                ViewModel.PasteSlideCommand.Execute(null);
                e.Handled = true;
                break;
            case System.Windows.Input.Key.D when ctrl:
                ViewModel.DuplicateSlideCommand.Execute(null);
                e.Handled = true;
                break;
            case System.Windows.Input.Key.Enter:
                ViewModel.NewSlideCommand.Execute(null);
                e.Handled = true;
                break;
        }
    }

    private void OnSorterDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (IndexAt(SorterList, e.OriginalSource as DependencyObject) < 0) return;
        ViewModel.SetViewCommand.Execute("normal");
    }

    // ─────────────────────────────── Notas del orador ───────────────────────────────

    private void OnNotesLostFocus(object sender, KeyboardFocusChangedEventArgs e) => ViewModel.CommitNotes();

    private void OnNotesTextChanged(object sender, TextChangedEventArgs e)
    {
        if (_applyingAutoCorrect || !NotesBox.IsKeyboardFocused) return;
        var engine = _document.Services.Proofing.AutoCorrect;
        if (!engine.Options.Enabled) return;
        var change = e.Changes.FirstOrDefault();
        if (change is null || change.AddedLength != 1 || change.RemovedLength > 0 || change.Offset >= NotesBox.Text.Length) return;
        var ch = NotesBox.Text[change.Offset];
        if (!AutoCorrectEngine.IsWordTerminator(ch)) return;
        var lineStart = NotesBox.Text.LastIndexOf('\n', Math.Max(0, change.Offset - 1)) + 1;
        if (change.Offset > 0 && NotesBox.Text[change.Offset - 1] == '\n') lineStart = change.Offset;
        var before = NotesBox.Text[lineStart..change.Offset];
        if (ch == ' ' && engine.ShouldSuppressSpace(before))
        {
            Replace(change.Offset, 1, "");
            return;
        }
        if (engine.OnWordCompleted(before) is { } fix) Replace(lineStart + fix.Start, fix.Length, fix.Replacement);
    }

    private void Replace(int start, int length, string replacement)
    {
        var caret = NotesBox.CaretIndex;
        _applyingAutoCorrect = true;
        try
        {
            NotesBox.Select(start, length);
            NotesBox.SelectedText = replacement;
            NotesBox.CaretIndex = Math.Max(0, caret + replacement.Length - length);
        }
        finally
        {
            _applyingAutoCorrect = false;
        }
    }

    // ─────────────────────────────── Barra de estado ───────────────────────────────

    private FrameworkElement BuildStatusBar()
    {
        var panel = new StackPanel { Orientation = Orientation.Horizontal, DataContext = ViewModel };
        var counter = new TextBlock { Foreground = Brushes.White, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(8, 0, 12, 0) };
        counter.SetBinding(TextBlock.TextProperty, nameof(SlidesViewModel.SlideStatus));
        panel.Children.Add(counter);

        ToggleButton Toggle(string text, string path)
        {
            var t = new ToggleButton { Content = text, Foreground = Brushes.White, Background = Brushes.Transparent, BorderThickness = new Thickness(0), Cursor = Cursors.Hand, FocusVisualStyle = null, Focusable = false };
            t.SetBinding(ToggleButton.IsCheckedProperty, new Binding(path) { Mode = BindingMode.TwoWay });
            t.Template = StatusTemplate();
            return t;
        }
        panel.Children.Add(Toggle("Notas", nameof(SlidesViewModel.ShowNotes)));
        panel.Children.Add(Toggle("ABC✓ Ortografía", nameof(SlidesViewModel.SpellEnabled)));
        panel.Children.Add(Toggle("Autocorrección", nameof(SlidesViewModel.AutoCorrectEnabled)));

        var present = new Button
        {
            Content = new TextBlock { Text = "", FontFamily = new FontFamily("Segoe Fluent Icons, Segoe MDL2 Assets"), Foreground = Brushes.White, FontSize = 12 },
            ToolTip = "Presentación desde la diapositiva actual (Mayús+F5)",
            Background = Brushes.Transparent,
            BorderThickness = new Thickness(0),
            Padding = new Thickness(8, 1, 8, 1),
            Cursor = Cursors.Hand,
            Focusable = false,
            Command = ViewModel.StartShowCommand,
            CommandParameter = "current",
        };
        panel.Children.Add(present);

        var slider = new Slider { Width = 90, Minimum = 0.1, Maximum = 4, Value = 1, VerticalAlignment = VerticalAlignment.Center, Focusable = false, IsMoveToPointEnabled = true, Margin = new Thickness(10, 0, 0, 0) };
        slider.ValueChanged += (_, e) => { if (Math.Abs(e.NewValue - Editor.Zoom) > 0.005) Editor.SetZoom(e.NewValue); };
        Editor.ZoomChanged += (_, _) => { if (Math.Abs(slider.Value - Editor.Zoom) > 0.005) slider.Value = Editor.Zoom; };
        panel.Children.Add(slider);
        var zoom = new TextBlock { Foreground = Brushes.White, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(8, 0, 4, 0), MinWidth = 40 };
        zoom.SetBinding(TextBlock.TextProperty, nameof(SlidesViewModel.ZoomText));
        panel.Children.Add(zoom);
        var fit = new Button
        {
            Content = new TextBlock { Text = "", FontFamily = new FontFamily("Segoe Fluent Icons, Segoe MDL2 Assets"), Foreground = Brushes.White, FontSize = 12 },
            ToolTip = "Ajustar la diapositiva a la ventana",
            Background = Brushes.Transparent,
            BorderThickness = new Thickness(0),
            Padding = new Thickness(6, 1, 6, 1),
            Cursor = Cursors.Hand,
            Focusable = false,
            Command = ViewModel.ZoomFitCommand,
        };
        panel.Children.Add(fit);
        return panel;
    }

    private static ControlTemplate StatusTemplate()
    {
        var template = new ControlTemplate(typeof(ToggleButton));
        var border = new FrameworkElementFactory(typeof(Border));
        border.SetValue(Border.PaddingProperty, new Thickness(8, 1, 8, 1));
        border.SetValue(Border.CornerRadiusProperty, new CornerRadius(3));
        border.SetValue(Border.BackgroundProperty, Brushes.Transparent);
        var content = new FrameworkElementFactory(typeof(ContentPresenter));
        content.SetValue(ContentPresenter.VerticalAlignmentProperty, VerticalAlignment.Center);
        border.AppendChild(content);
        template.VisualTree = border;
        var off = new Trigger { Property = ToggleButton.IsCheckedProperty, Value = false };
        off.Setters.Add(new Setter(UIElement.OpacityProperty, 0.55));
        template.Triggers.Add(off);
        return template;
    }
}
