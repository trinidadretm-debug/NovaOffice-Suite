using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace NovaOffice.UI.Dialogs;

/// <summary>
/// Constructor de diálogos sencillos (etiqueta + control por fila, Aceptar/Cancelar) con los colores del
/// tema activo. Lo usan todos los módulos para mantener los diálogos pequeños y coherentes.
/// </summary>
public sealed class DialogBuilder
{
    private readonly Grid _grid = new() { Margin = new Thickness(20, 18, 20, 8) };
    private int _row;

    public DialogBuilder(Window? owner, string title, double width = 440, double labelWidth = 170)
    {
        Window = new Window
        {
            Title = title,
            Owner = owner,
            Width = width,
            SizeToContent = SizeToContent.Height,
            ResizeMode = ResizeMode.NoResize,
            WindowStartupLocation = owner is null ? WindowStartupLocation.CenterScreen : WindowStartupLocation.CenterOwner,
            ShowInTaskbar = false,
            FontFamily = new FontFamily("Segoe UI"),
            FontSize = 13,
        };
        Window.SetResourceReference(Control.BackgroundProperty, "Brush.Window");
        Window.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
        _grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(labelWidth) });
        _grid.ColumnDefinitions.Add(new ColumnDefinition());
    }

    public Window Window { get; }

    public T Row<T>(string label, T control) where T : FrameworkElement
    {
        _grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        var text = new TextBlock { Text = label, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 5, 10, 5), TextWrapping = TextWrapping.Wrap };
        Grid.SetRow(text, _row);
        control.Margin = new Thickness(0, 5, 0, 5);
        Grid.SetRow(control, _row);
        Grid.SetColumn(control, 1);
        _grid.Children.Add(text);
        _grid.Children.Add(control);
        _row++;
        return control;
    }

    public T Full<T>(T element) where T : FrameworkElement
    {
        _grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        Grid.SetRow(element, _row);
        Grid.SetColumnSpan(element, 2);
        element.Margin = new Thickness(0, 6, 0, 6);
        _grid.Children.Add(element);
        _row++;
        return element;
    }

    public TextBlock Note(string text) => Full(new TextBlock { Text = text, TextWrapping = TextWrapping.Wrap, Opacity = 0.75, FontSize = 12 });

    public bool Show(Func<bool>? validate = null, string okText = "Aceptar")
    {
        var ok = new Button { Content = okText, IsDefault = true, MinWidth = 90, Padding = new Thickness(12, 5, 12, 5), Margin = new Thickness(0, 0, 8, 0) };
        var cancel = new Button { Content = "Cancelar", IsCancel = true, MinWidth = 90, Padding = new Thickness(12, 5, 12, 5) };
        ok.Click += (_, _) =>
        {
            if (validate is null || validate()) Window.DialogResult = true;
        };
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(20, 8, 20, 16) };
        buttons.Children.Add(ok);
        buttons.Children.Add(cancel);
        var root = new StackPanel();
        root.Children.Add(_grid);
        root.Children.Add(buttons);
        Window.Content = root;
        Window.Loaded += (_, _) =>
        {
            var first = _grid.Children.OfType<Control>().FirstOrDefault(c => c is TextBox or ComboBox);
            first?.Focus();
            if (first is TextBox tb) tb.SelectAll();
        };
        return Window.ShowDialog() == true;
    }

    // ─────────────────────────────── Controles ───────────────────────────────

    public static TextBox Box(string text = "", bool multiline = false) => new()
    {
        Text = text,
        Padding = new Thickness(4, 3, 4, 3),
        AcceptsReturn = multiline,
        TextWrapping = multiline ? TextWrapping.Wrap : TextWrapping.NoWrap,
        MinHeight = multiline ? 60 : 0,
        VerticalScrollBarVisibility = multiline ? ScrollBarVisibility.Auto : ScrollBarVisibility.Disabled,
    };

    public static ComboBox Combo<T>(IEnumerable<(T Value, string Label)> items, T selected)
    {
        var combo = new ComboBox { DisplayMemberPath = "Label", SelectedValuePath = "Value", Padding = new Thickness(6, 4, 6, 4) };
        combo.ItemsSource = items.Select(i => new Option(i.Value, i.Label)).ToList();
        combo.SelectedValue = selected;
        return combo;
    }

    public sealed record Option(object? Value, string Label);

    public static double? Number(TextBox box) =>
        double.TryParse(box.Text.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : null;

    public static string Fmt(double v) => v.ToString("0.##", CultureInfo.InvariantCulture);

    // ─────────────────────────────── Mensajes ───────────────────────────────

    public static void Info(Window? owner, string message, string title = "NovaOffice") =>
        Show(owner, message, title, MessageBoxButton.OK, MessageBoxImage.Information);

    public static void Error(Window? owner, string message, string title = "NovaOffice") =>
        Show(owner, message, title, MessageBoxButton.OK, MessageBoxImage.Error);

    public static bool Confirm(Window? owner, string message, string title = "NovaOffice") =>
        Show(owner, message, title, MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes;

    public static string? Prompt(Window? owner, string title, string label, string value)
    {
        var b = new DialogBuilder(owner, title);
        var box = b.Row(label, Box(value));
        return b.Show() ? box.Text : null;
    }

    private static MessageBoxResult Show(Window? owner, string message, string title, MessageBoxButton buttons, MessageBoxImage image) =>
        owner is null ? MessageBox.Show(message, title, buttons, image) : MessageBox.Show(owner, message, title, buttons, image);
}
