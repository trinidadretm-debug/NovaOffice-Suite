using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Rendering;
using NovaOffice.UI.Dialogs;

namespace NovaOffice.Slides.Views;

/// <summary>Diálogos del patrón: pie de página y aspecto del tema.</summary>
internal static class MasterDialogs
{
    public static SlideFooter? EditFooter(Window? owner, SlideFooter footer)
    {
        var b = new DialogBuilder(owner, "Pie de página y número", 440, 130);
        var text = b.Row("Pie de página:", DialogBuilder.Box(footer.Text));
        var number = b.Row("", new CheckBox { Content = "Número de diapositiva", IsChecked = footer.ShowNumber });
        var skip = b.Row("", new CheckBox { Content = "No mostrar en la diapositiva de título", IsChecked = footer.SkipTitle });
        b.Note("Se aplica a todas las diapositivas.");
        return b.Show() ? new SlideFooter(text.Text.Trim(), number.IsChecked == true, skip.IsChecked == true) : null;
    }

    public static SlideTheme? EditTheme(Window? owner, SlideTheme theme)
    {
        var b = new DialogBuilder(owner, "Colores y fuentes del tema", 480, 170);
        var name = b.Row("Nombre:", DialogBuilder.Box(SlideThemes.All.Contains(theme) ? theme.Name + " personalizado" : theme.Name));
        var fonts = ViewModels.SlidesViewModel.FontFamilies;
        ComboBox Fonts(string value) => new() { ItemsSource = fonts, Text = value, IsEditable = true };
        var major = b.Row("Fuente de los títulos:", Fonts(theme.MajorFont));
        var minor = b.Row("Fuente del texto:", Fonts(theme.MinorFont));
        var colors = new[] { ("Texto oscuro:", theme.Dark1), ("Fondo claro:", theme.Light1), ("Oscuro 2:", theme.Dark2), ("Claro 2:", theme.Light2) }
            .Concat(theme.Accents.Select((a, i) => ($"Énfasis {i + 1}:", a))).Select(c => ColorRow(b, c.Item1, c.Item2)).ToList();
        var dark = b.Row("", new CheckBox { Content = "Fondo oscuro con texto claro", IsChecked = theme.IsDark });
        var gradient = ColorRow(b, "Degradado hasta:", theme.BackgroundTo ?? "");
        var decoration = b.Row("Adorno:", DialogBuilder.Combo(new[]
        {
            (ThemeDecoration.None, "Ninguno"), (ThemeDecoration.BottomBar, "Barra inferior"), (ThemeDecoration.LeftBar, "Barra izquierda"),
            (ThemeDecoration.TopBand, "Banda superior"), (ThemeDecoration.Corner, "Esquina"),
        }, theme.Decoration));
        b.Note("Los colores se escriben como #RRGGBB. Deje vacío el degradado para un fondo liso.");
        if (!b.Show(() =>
            {
                if (colors.All(c => Hex(c.Text) is not null) && (gradient.Text.Trim().Length == 0 || Hex(gradient.Text) is not null)
                    && major.Text.Trim().Length > 0 && minor.Text.Trim().Length > 0) return true;
                DialogBuilder.Error(b.Window, "Revise las fuentes y los colores: cada color se escribe como #RRGGBB, por ejemplo #C43E1C.");
                return false;
            })) return null;
        var values = colors.Select(c => Hex(c.Text)!).ToList();
        var result = theme with
        {
            Name = name.Text.Trim() is { Length: > 0 } n ? n : "Tema personalizado",
            MajorFont = major.Text.Trim(), MinorFont = minor.Text.Trim(),
            Dark1 = values[0], Light1 = values[1], Dark2 = values[2], Light2 = values[3], Accents = values.Skip(4).ToArray(),
            IsDark = dark.IsChecked == true, BackgroundTo = Hex(gradient.Text), Decoration = (ThemeDecoration)decoration.SelectedValue,
        };
        // Los arreglos se comparan por referencia: sin cambios de verdad no se registra nada.
        return result with { Name = theme.Name, Accents = theme.Accents } == theme && result.Accents.SequenceEqual(theme.Accents) ? null : result;
    }

    private static TextBox ColorRow(DialogBuilder b, string label, string value)
    {
        var box = DialogBuilder.Box(value);
        var swatch = new Border { Width = 26, Margin = new Thickness(6, 0, 0, 0), BorderThickness = new Thickness(1), BorderBrush = Brushes.Gray };
        void Paint() => swatch.Background = Hex(box.Text) is { } hex ? SlideRenderer.Brush(hex) : Brushes.Transparent;
        box.TextChanged += (_, _) => Paint();
        Paint();
        var panel = new DockPanel();
        DockPanel.SetDock(swatch, Dock.Right);
        panel.Children.Add(swatch);
        panel.Children.Add(box);
        b.Row(label, panel);
        return box;
    }

    private static string? Hex(string text)
    {
        var value = text.Trim().TrimStart('#');
        return Regex.IsMatch(value, "^[0-9A-Fa-f]{6}$") ? "#" + value.ToUpperInvariant() : null;
    }
}
