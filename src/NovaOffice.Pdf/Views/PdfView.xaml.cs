using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using NovaOffice.Pdf.Engine.Pdfium;
using NovaOffice.Pdf.ViewModels;

namespace NovaOffice.Pdf.Views;

public partial class PdfView : UserControl
{
    private Point _dragStart;
    private int _dragIndex = -1;

    public PdfView(PdfDocument document)
    {
        InitializeComponent();
        ViewModel = new PdfViewModel(document, Viewer);
        DataContext = ViewModel;
        StatusBar = BuildStatusBar();

        void Key(Key key, ModifierKeys modifiers, ICommand command, object? parameter = null) =>
            InputBindings.Add(new KeyBinding(command, key, modifiers) { CommandParameter = parameter });
        Key(System.Windows.Input.Key.P, ModifierKeys.Control, ViewModel.PrintCommand);
        Key(System.Windows.Input.Key.F3, ModifierKeys.None, ViewModel.SearchCommand, "next");
        Key(System.Windows.Input.Key.F3, ModifierKeys.Shift, ViewModel.SearchCommand, "previous");
        Key(System.Windows.Input.Key.OemPlus, ModifierKeys.Control, ViewModel.ZoomCommand, "in");
        Key(System.Windows.Input.Key.OemMinus, ModifierKeys.Control, ViewModel.ZoomCommand, "out");
        Key(System.Windows.Input.Key.D0, ModifierKeys.Control, ViewModel.ZoomCommand, "100");
        InputBindings.Add(new KeyBinding(new RelayCommandShim(() =>
        {
            Ribbon.SelectedIndex = 0;
            SearchBox.Focus();
            SearchBox.SelectAll();
        }), System.Windows.Input.Key.F, ModifierKeys.Control));

        ViewModel.PropertyChanged += (_, e) =>
        {
            if (e.PropertyName == nameof(PdfViewModel.SelectedThumbIndex) && ThumbList.SelectedItem is { } item)
                ThumbList.ScrollIntoView(item);
        };
        Loaded += (_, _) => Viewer.Focus();
    }

    public PdfViewModel ViewModel { get; }
    public FrameworkElement StatusBar { get; }

    public void CommitPendingEdits() => Viewer.CommitEdit();

    /// <summary>Convierte índices base 0 en números de página.</summary>
    public static IValueConverter PlusOne { get; } = new PlusOneConverter();

    private sealed class PlusOneConverter : IValueConverter
    {
        public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture) => value is int i ? (i + 1).ToString(culture) : "";
        public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => Binding.DoNothing;
    }

    private sealed class RelayCommandShim(Action action) : ICommand
    {
        public bool CanExecute(object? parameter) => true;
        public void Execute(object? parameter) => action();
        public event EventHandler? CanExecuteChanged { add { } remove { } }
    }

    // ───────────────────────────── Panel lateral ─────────────────────────────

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
        DragDrop.DoDragDrop((DependencyObject)sender, new DataObject("NovaPDF.PageIndex", index), DragDropEffects.Move);
    }

    private void OnThumbDrop(object sender, DragEventArgs e)
    {
        if (e.Data.GetData("NovaPDF.PageIndex") is not int from) return;
        var to = IndexAt((ListBox)sender, e.OriginalSource as DependencyObject);
        if (to < 0) to = ViewModel.Thumbs.Count - 1;
        ViewModel.MovePageTo(from, to);
        e.Handled = true;
    }

    private void OnThumbClick(object sender, MouseButtonEventArgs e)
    {
        var index = IndexAt(ThumbList, e.OriginalSource as DependencyObject);
        if (index >= 0) Viewer.GoToPage(index);
    }

    private void OnThumbKeyDown(object sender, KeyEventArgs e)
    {
        switch (e.Key)
        {
            case System.Windows.Input.Key.Delete:
                ViewModel.DeletePagesCommand.Execute(null);
                e.Handled = true;
                break;
            case System.Windows.Input.Key.Enter:
                if (ThumbList.SelectedIndex >= 0) Viewer.GoToPage(ThumbList.SelectedIndex);
                e.Handled = true;
                break;
        }
    }

    private void OnBookmarkSelected(object sender, RoutedPropertyChangedEventArgs<object> e)
    {
        if (e.NewValue is BookmarkItem item) ViewModel.GoToBookmarkCommand.Execute(item);
    }

    private void OnCommentSelected(object sender, SelectionChangedEventArgs e)
    {
        if (e.AddedItems.Count > 0 && e.AddedItems[0] is CommentItem item) ViewModel.GoToCommentCommand.Execute(item);
    }

    private void OnSearchResultSelected(object sender, SelectionChangedEventArgs e)
    {
        if (e.AddedItems.Count > 0 && e.AddedItems[0] is PdfSearchHit hit) ViewModel.ShowSearchHitCommand.Execute(hit);
    }

    private void OnSearchKey(object sender, KeyEventArgs e)
    {
        if (e.Key != System.Windows.Input.Key.Enter) return;
        ViewModel.SearchCommand.Execute(ViewModel.SearchResults.Count > 0 && Keyboard.Modifiers == ModifierKeys.None ? "next" : null);
        if (ViewModel.SearchResults.Count > 0) SidePanel.SelectedIndex = SidePanel.SelectedIndex == 0 ? 0 : SidePanel.SelectedIndex;
        e.Handled = true;
    }

    private void OnStampChosen(object sender, RoutedEventArgs e)
    {
        if (sender is MenuItem { DataContext: ValueTuple<string, Color> stamp })
        {
            ViewModel.StampLabel = stamp.Item1;
            ViewModel.SetToolCommand.Execute("Stamp");
        }
    }

    // ───────────────────────────── Barra de estado ─────────────────────────────

    private FrameworkElement BuildStatusBar()
    {
        var panel = new StackPanel { Orientation = Orientation.Horizontal, DataContext = ViewModel };
        TextBlock Text(string path, double margin = 12)
        {
            var t = new TextBlock { Foreground = Brushes.White, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(8, 0, margin, 0) };
            t.SetBinding(TextBlock.TextProperty, path);
            return t;
        }
        var security = Text(nameof(PdfViewModel.SecurityStatus));
        security.FontWeight = FontWeights.SemiBold;
        panel.Children.Add(security);
        panel.Children.Add(Text(nameof(PdfViewModel.PageStatus), 4));

        var go = new TextBox { Width = 38, Margin = new Thickness(0, 2, 10, 2), Padding = new Thickness(2, 0, 2, 0), ToolTip = "Ir a la página (Entrar)", VerticalContentAlignment = VerticalAlignment.Center };
        go.KeyDown += (_, e) =>
        {
            if (e.Key != System.Windows.Input.Key.Enter) return;
            ViewModel.GoToPageCommand.Execute(go.Text);
            go.Text = "";
            Viewer.Focus();
        };
        panel.Children.Add(go);

        Button Icon(string glyph, string tip, ICommand command, object? parameter = null) => new()
        {
            Content = new TextBlock { Text = glyph, FontFamily = new FontFamily("Segoe Fluent Icons, Segoe MDL2 Assets"), Foreground = Brushes.White, FontSize = 12 },
            ToolTip = tip,
            Background = Brushes.Transparent,
            BorderThickness = new Thickness(0),
            Padding = new Thickness(6, 1, 6, 1),
            Cursor = Cursors.Hand,
            Focusable = false,
            Command = command,
            CommandParameter = parameter,
        };
        panel.Children.Add(Icon("", "Alejar", ViewModel.ZoomCommand, "out"));
        var zoom = Text(nameof(PdfViewModel.ZoomText), 0);
        zoom.MinWidth = 42;
        zoom.TextAlignment = TextAlignment.Center;
        panel.Children.Add(zoom);
        panel.Children.Add(Icon("", "Acercar", ViewModel.ZoomCommand, "in"));
        panel.Children.Add(Icon("", "Ajustar al ancho", ViewModel.ZoomCommand, "width"));
        panel.Children.Add(Icon("", "Página completa", ViewModel.ZoomCommand, "page"));
        return panel;
    }
}
