using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using NovaOffice.Writer.Editing;
using NovaOffice.Writer.Model;
using NovaOffice.Writer.Printing;

namespace NovaOffice.Writer.Views;

/// <summary>Buscar y reemplazar (ventana no modal, como en Word).</summary>
public sealed class FindReplaceWindow : Window
{
    private readonly EditorController _editor;
    private readonly TextBox _find = new() { Padding = new Thickness(4, 3, 4, 3) };
    private readonly TextBox _replace = new() { Padding = new Thickness(4, 3, 4, 3) };
    private readonly CheckBox _matchCase = new() { Content = "Coincidir mayúsculas y minúsculas", Margin = new Thickness(0, 4, 0, 0) };
    private readonly CheckBox _wholeWord = new() { Content = "Solo palabras completas", Margin = new Thickness(0, 4, 0, 0) };
    private readonly TextBlock _status = new() { Margin = new Thickness(0, 10, 0, 0), Opacity = 0.8, TextWrapping = TextWrapping.Wrap };
    private readonly StackPanel _replaceRow = new();
    private readonly Button _replaceButton;
    private readonly Button _replaceAllButton;

    public FindReplaceWindow(EditorController editor)
    {
        _editor = editor;
        Title = "Buscar y reemplazar";
        Width = 440;
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.NoResize;
        ShowInTaskbar = false;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        FontFamily = new FontFamily("Segoe UI");
        FontSize = 13;
        SetResourceReference(BackgroundProperty, "Brush.Window");
        SetResourceReference(ForegroundProperty, "Brush.Text");

        var root = new StackPanel { Margin = new Thickness(18) };
        root.Children.Add(new TextBlock { Text = "Buscar:" });
        root.Children.Add(_find);
        _replaceRow.Children.Add(new TextBlock { Text = "Reemplazar con:", Margin = new Thickness(0, 8, 0, 0) });
        _replaceRow.Children.Add(_replace);
        root.Children.Add(_replaceRow);
        root.Children.Add(_matchCase);
        root.Children.Add(_wholeWord);

        var buttons = new WrapPanel { Margin = new Thickness(0, 12, 0, 0) };
        buttons.Children.Add(MakeButton("Anterior", (_, _) => Find(false)));
        var next = MakeButton("Buscar siguiente", (_, _) => Find(true));
        next.IsDefault = true;
        buttons.Children.Add(next);
        _replaceButton = MakeButton("Reemplazar", (_, _) => ReplaceOne());
        _replaceAllButton = MakeButton("Reemplazar todo", (_, _) => ReplaceAll());
        buttons.Children.Add(_replaceButton);
        buttons.Children.Add(_replaceAllButton);
        root.Children.Add(buttons);
        root.Children.Add(_status);
        Content = root;

        PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape) Close();
        };
    }

    private static Button MakeButton(string text, RoutedEventHandler click)
    {
        var b = new Button { Content = text, Padding = new Thickness(10, 4, 10, 4), Margin = new Thickness(0, 0, 6, 6) };
        b.Click += click;
        return b;
    }

    public void Prepare(bool replace, string? initial)
    {
        _replaceRow.Visibility = _replaceButton.Visibility = _replaceAllButton.Visibility = replace ? Visibility.Visible : Visibility.Collapsed;
        Title = replace ? "Buscar y reemplazar" : "Buscar";
        if (!string.IsNullOrEmpty(initial) && !initial.Contains('\n')) _find.Text = initial;
        _find.Focus();
        _find.SelectAll();
    }

    private FindOptions Options => new(_matchCase.IsChecked == true, _wholeWord.IsChecked == true);

    private void Find(bool forward)
    {
        if (_find.Text.Length == 0) return;
        var found = _editor.FindNext(_find.Text, Options, forward);
        _status.Text = found ? $"{_editor.CountMatches(_find.Text, Options)} coincidencias en el documento." : $"No se encontró «{_find.Text}».";
    }

    private void ReplaceOne()
    {
        if (_find.Text.Length == 0) return;
        var more = _editor.ReplaceCurrent(_find.Text, _replace.Text, Options);
        _status.Text = more ? "Reemplazado. Siguiente coincidencia seleccionada." : "No hay más coincidencias.";
    }

    private void ReplaceAll()
    {
        if (_find.Text.Length == 0) return;
        var count = _editor.ReplaceAll(_find.Text, _replace.Text, Options);
        _status.Text = count == 0 ? $"No se encontró «{_find.Text}»." : $"Se hicieron {count} reemplazos. Ctrl+Z los deshace todos a la vez.";
    }
}

/// <summary>Vista previa de impresión con las páginas reales, encabezados y pies.</summary>
public sealed class PrintPreviewWindow : Window
{
    private readonly IDisposable _lifetime;

    public PrintPreviewWindow(WriterDocumentModel model, string title)
    {
        Title = $"Vista previa de impresión — {title}";
        Width = 1000;
        Height = 760;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        FontFamily = new FontFamily("Segoe UI");
        SetResourceReference(BackgroundProperty, "Brush.Window");

        var (sequence, lifetime) = PrintService.CreatePreview(model);
        _lifetime = lifetime;
        var viewer = new DocumentViewer { Document = sequence };

        var print = new Button { Content = "Imprimir…", Padding = new Thickness(14, 5, 14, 5), Margin = new Thickness(10, 8, 10, 8), HorizontalAlignment = HorizontalAlignment.Left };
        print.Click += (_, _) => PrintService.Print(model, title, this);
        var dock = new DockPanel();
        DockPanel.SetDock(print, Dock.Top);
        dock.Children.Add(print);
        dock.Children.Add(viewer);
        Content = dock;
        Closed += (_, _) => _lifetime.Dispose();
        PreviewKeyDown += (_, e) => { if (e.Key == Key.Escape) Close(); };
    }
}

/// <summary>Modo lectura a pantalla completa, sin la cinta ni el cursor.</summary>
public sealed class ReadingModeWindow : Window
{
    public ReadingModeWindow(WriterDocumentModel model, string title)
    {
        Title = $"Modo lectura — {title}";
        WindowState = WindowState.Maximized;
        Background = new SolidColorBrush(Color.FromRgb(0xF7, 0xF3, 0xEA));
        var (doc, _) = PrintService.CreatePrintDocument(model);
        doc.Background = Background;
        doc.ColumnWidth = 520;
        doc.PagePadding = new Thickness(48);
        doc.FontSize *= 1.15;
        var reader = new FlowDocumentReader
        {
            Document = doc,
            ViewingMode = FlowDocumentReaderViewingMode.TwoPage,
            IsFindEnabled = true,
            IsPrintEnabled = false,
        };
        var hint = new TextBlock
        {
            Text = "Esc para salir · Flechas para pasar página",
            Foreground = Brushes.Gray,
            Margin = new Thickness(16, 8, 16, 4),
            HorizontalAlignment = HorizontalAlignment.Right,
        };
        var dock = new DockPanel();
        DockPanel.SetDock(hint, Dock.Top);
        dock.Children.Add(hint);
        dock.Children.Add(reader);
        Content = dock;
        PreviewKeyDown += (_, e) => { if (e.Key == Key.Escape) Close(); };
    }
}
