using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Views;

/// <summary>
/// Diálogos de NovaWriter construidos en código con los colores del tema activo
/// (las claves Brush.* del shell), para mantenerlos pequeños y coherentes.
/// </summary>
public static class Dialogs
{
    public static void Info(Window? owner, string message, string title = "NovaWriter") =>
        Show(owner, message, title, MessageBoxButton.OK, MessageBoxImage.Information);

    public static void Error(Window? owner, string message) =>
        Show(owner, message, "NovaWriter", MessageBoxButton.OK, MessageBoxImage.Error);

    public static bool Confirm(Window? owner, string message) =>
        Show(owner, message, "NovaWriter", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes;

    private static MessageBoxResult Show(Window? owner, string message, string title, MessageBoxButton buttons, MessageBoxImage image) =>
        owner is null ? MessageBox.Show(message, title, buttons, image) : MessageBox.Show(owner, message, title, buttons, image);

    // ─────────────────────────────── Constructor genérico ───────────────────────────────

    private sealed class Builder
    {
        private readonly Grid _grid = new() { Margin = new Thickness(20, 18, 20, 8) };
        private int _row;

        public Builder(Window? owner, string title, double width = 440)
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
            _grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(170) });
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

        public void Full(FrameworkElement element)
        {
            _grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            Grid.SetRow(element, _row);
            Grid.SetColumnSpan(element, 2);
            element.Margin = new Thickness(0, 6, 0, 6);
            _grid.Children.Add(element);
            _row++;
        }

        public bool Show(Func<bool>? validate = null)
        {
            var ok = new Button { Content = "Aceptar", IsDefault = true, MinWidth = 90, Padding = new Thickness(12, 5, 12, 5), Margin = new Thickness(0, 0, 8, 0) };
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
                var first = FindFirstInput(_grid);
                first?.Focus();
                if (first is TextBox tb) tb.SelectAll();
            };
            return Window.ShowDialog() == true;
        }

        private static Control? FindFirstInput(Panel panel) =>
            panel.Children.OfType<Control>().FirstOrDefault(c => c is TextBox or ComboBox);
    }

    private static TextBox Box(string text = "", bool multiline = false) => new()
    {
        Text = text,
        Padding = new Thickness(4, 3, 4, 3),
        AcceptsReturn = multiline,
        TextWrapping = multiline ? TextWrapping.Wrap : TextWrapping.NoWrap,
        MinHeight = multiline ? 60 : 0,
        VerticalScrollBarVisibility = multiline ? ScrollBarVisibility.Auto : ScrollBarVisibility.Disabled,
    };

    private static ComboBox Combo<T>(IEnumerable<(T Value, string Label)> items, T selected)
    {
        var combo = new ComboBox { DisplayMemberPath = "Label", SelectedValuePath = "Value", Padding = new Thickness(6, 4, 6, 4) };
        combo.ItemsSource = items.Select(i => new { Value = (object?)i.Value, i.Label }).ToList();
        combo.SelectedValue = selected;
        return combo;
    }

    private static double? Number(TextBox box)
    {
        return double.TryParse(box.Text.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : null;
    }

    private static string Fmt(double v) => v.ToString("0.##", CultureInfo.InvariantCulture);

    // ─────────────────────────────── Diálogos ───────────────────────────────

    public static string? Prompt(Window? owner, string title, string label, string value)
    {
        var b = new Builder(owner, title);
        var box = b.Row(label, Box(value));
        return b.Show() ? box.Text : null;
    }

    public static (int Rows, int Columns)? TableSize(Window? owner)
    {
        var b = new Builder(owner, "Insertar tabla", 360);
        var cols = b.Row("Número de columnas:", Box("3"));
        var rows = b.Row("Número de filas:", Box("3"));
        bool Valid() => Number(rows) is >= 1 and <= 200 && Number(cols) is >= 1 and <= 30;
        if (!b.Show(() =>
            {
                if (Valid()) return true;
                Error(b.Window, "Indique entre 1 y 200 filas y entre 1 y 30 columnas.");
                return false;
            })) return null;
        return ((int)Number(rows)!.Value, (int)Number(cols)!.Value);
    }

    public static (string Address, string Text)? Hyperlink(Window? owner, string selectedText)
    {
        var b = new Builder(owner, "Insertar hipervínculo", 480);
        var text = b.Row("Texto que se mostrará:", Box(selectedText));
        var address = b.Row("Dirección (web o correo):", Box("https://"));
        b.Full(new TextBlock { Text = "Para abrir un vínculo mientras edita: Ctrl+clic.", Opacity = 0.7, FontSize = 12 });
        return b.Show(() =>
        {
            if (address.Text.Trim().Length > 8 || address.Text.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase)) return true;
            Error(b.Window, "Escriba la dirección del vínculo.");
            return false;
        }) ? (address.Text.Trim(), text.Text) : null;
    }

    public static PageSetup? PageSetup(Window? owner, PageSetup current)
    {
        var b = new Builder(owner, "Configurar página", 460);
        var paper = b.Row("Tamaño del papel:", Combo(new[]
        {
            (PaperKind.Letter, "Carta (21,59 × 27,94 cm)"), (PaperKind.A4, "A4 (21 × 29,7 cm)"), (PaperKind.Legal, "Legal / Oficio (21,59 × 35,56 cm)"),
        }, current.Paper));
        var orientation = b.Row("Orientación:", Combo(new[]
        {
            (PageOrientation.Portrait, "Vertical"), (PageOrientation.Landscape, "Horizontal"),
        }, current.Orientation));
        var top = b.Row("Margen superior (cm):", Box(Fmt(Units.DipToCm(current.MarginTop))));
        var bottom = b.Row("Margen inferior (cm):", Box(Fmt(Units.DipToCm(current.MarginBottom))));
        var left = b.Row("Margen izquierdo (cm):", Box(Fmt(Units.DipToCm(current.MarginLeft))));
        var right = b.Row("Margen derecho (cm):", Box(Fmt(Units.DipToCm(current.MarginRight))));
        var columns = b.Row("Columnas:", Combo(new[] { (1, "Una"), (2, "Dos"), (3, "Tres") }, current.Columns));
        var gap = b.Row("Espacio entre columnas (cm):", Box(Fmt(Units.DipToCm(current.ColumnGap))));

        bool Valid() => new[] { top, bottom, left, right, gap }.All(t => Number(t) is >= 0 and <= 10);
        if (!b.Show(() =>
            {
                if (Valid()) return true;
                Error(b.Window, "Los márgenes deben estar entre 0 y 10 cm.");
                return false;
            })) return null;

        current.Paper = (PaperKind)paper.SelectedValue;
        current.Orientation = (PageOrientation)orientation.SelectedValue;
        current.MarginTop = Units.CmToDip(Number(top)!.Value);
        current.MarginBottom = Units.CmToDip(Number(bottom)!.Value);
        current.MarginLeft = Units.CmToDip(Number(left)!.Value);
        current.MarginRight = Units.CmToDip(Number(right)!.Value);
        current.Columns = (int)columns.SelectedValue;
        current.ColumnGap = Units.CmToDip(Number(gap)!.Value);
        return current;
    }

    public static HeaderFooter? HeaderFooter(Window? owner, HeaderFooter current)
    {
        var b = new Builder(owner, "Encabezado y pie de página", 520);
        var header = b.Row("Encabezado:", Box(current.HeaderText, multiline: true));
        var footer = b.Row("Pie de página:", Box(current.FooterText, multiline: true));
        var numbers = b.Row("Número de página:", Combo(new[]
        {
            (PageNumberPosition.None, "Sin número"), (PageNumberPosition.FooterCenter, "Pie, centrado"),
            (PageNumberPosition.FooterRight, "Pie, a la derecha"), (PageNumberPosition.HeaderRight, "Encabezado, a la derecha"),
        }, current.PageNumbers));
        b.Full(new TextBlock
        {
            Text = "Puede escribir {PAGE} para el número de página y {NUMPAGES} para el total, por ejemplo: «Página {PAGE} de {NUMPAGES}».",
            TextWrapping = TextWrapping.Wrap, Opacity = 0.75, FontSize = 12,
        });
        if (!b.Show()) return null;
        current.HeaderText = header.Text.Replace("\r", "").TrimEnd('\n');
        current.FooterText = footer.Text.Replace("\r", "").TrimEnd('\n');
        current.PageNumbers = (PageNumberPosition)numbers.SelectedValue;
        return current;
    }

    public static ParagraphStyleDef? EditStyle(Window? owner, ParagraphStyleDef style)
    {
        var b = new Builder(owner, $"Modificar estilo: {style.Name}", 460);
        var font = b.Row("Fuente:", new ComboBox { ItemsSource = ViewModels.WriterViewModel.FontFamilies, IsEditable = true, Text = style.FontFamily });
        var size = b.Row("Tamaño (pt):", Box(Fmt(style.FontSizePt)));
        var bold = b.Row("Negrita:", new CheckBox { IsChecked = style.Bold });
        var italic = b.Row("Cursiva:", new CheckBox { IsChecked = style.Italic });
        var color = b.Row("Color (#RRGGBB):", Box(style.Color));
        var before = b.Row("Espacio antes (pt):", Box(Fmt(style.SpaceBeforePt)));
        var after = b.Row("Espacio después (pt):", Box(Fmt(style.SpaceAfterPt)));
        var line = b.Row("Interlineado (múltiplo):", Box(Fmt(style.LineSpacing)));
        var indent = b.Row("Sangría izquierda (pt):", Box(Fmt(style.IndentLeftPt)));
        var align = b.Row("Alineación:", Combo(new[]
        {
            (TextAlignment.Left, "Izquierda"), (TextAlignment.Center, "Centrada"), (TextAlignment.Right, "Derecha"), (TextAlignment.Justify, "Justificada"),
        }, style.Alignment));

        bool Valid()
        {
            try { ColorConverter.ConvertFromString(color.Text); }
            catch (FormatException) { return false; }
            return Number(size) is > 0 and < 400 && Number(before) is >= 0 && Number(after) is >= 0 && Number(line) is > 0 and <= 5 && Number(indent) is >= 0;
        }

        if (!b.Show(() =>
            {
                if (Valid()) return true;
                Error(b.Window, "Revise los valores: tamaño entre 1 y 400, espacios positivos, interlineado entre 0,5 y 5 y un color válido (#2B579A).");
                return false;
            })) return null;

        style.FontFamily = string.IsNullOrWhiteSpace(font.Text) ? style.FontFamily : font.Text;
        style.FontSizePt = Number(size)!.Value;
        style.Bold = bold.IsChecked == true;
        style.Italic = italic.IsChecked == true;
        style.Color = color.Text.StartsWith('#') ? color.Text : "#" + color.Text;
        style.SpaceBeforePt = Number(before)!.Value;
        style.SpaceAfterPt = Number(after)!.Value;
        style.LineSpacing = Number(line)!.Value;
        style.IndentLeftPt = Number(indent)!.Value;
        style.Alignment = (TextAlignment)align.SelectedValue;
        return style;
    }

    public static (double Left, double Right, double FirstLine)? Indents(Window? owner, (double Left, double Right, double FirstLine) current)
    {
        var b = new Builder(owner, "Sangría del párrafo", 400);
        var left = b.Row("Izquierda (cm):", Box(Fmt(current.Left)));
        var right = b.Row("Derecha (cm):", Box(Fmt(current.Right)));
        var first = b.Row("Primera línea (cm):", Box(Fmt(current.FirstLine)));
        b.Full(new TextBlock { Text = "Un valor negativo en «Primera línea» crea una sangría francesa.", Opacity = 0.75, FontSize = 12, TextWrapping = TextWrapping.Wrap });
        if (!b.Show(() => Number(left) is not null && Number(right) is not null && Number(first) is not null)) return null;
        return (Number(left)!.Value, Number(right)!.Value, Number(first)!.Value);
    }
}
