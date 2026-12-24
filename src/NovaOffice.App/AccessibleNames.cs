using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;

namespace NovaOffice.App;

/// <summary>
/// Da nombre accesible a los controles que sólo muestran un icono o un contenido compuesto, para que el
/// Narrador de Windows y otros lectores de pantalla los anuncien: usa su descripción emergente o su texto.
/// </summary>
internal static class AccessibleNames
{
    public static void Enable()
    {
        foreach (var type in new[] { typeof(ButtonBase), typeof(ComboBox), typeof(TextBoxBase) })
            // Con Loaded no sirve: WPF no lo lanza a los controles que sólo tienen un controlador de clase.
            EventManager.RegisterClassHandler(type, FrameworkElement.SizeChangedEvent, new SizeChangedEventHandler(OnFirstLayout));
    }

    private static void OnFirstLayout(object sender, SizeChangedEventArgs e)
    {
        if (sender is not Control control) return;
        if (!string.IsNullOrEmpty(AutomationProperties.GetName(control)) || AutomationProperties.GetLabeledBy(control) is not null) return;
        var tip = TextOf(control.ToolTip);
        var text = control is ButtonBase ? FirstTexts(control) : "";
        // «N», «K» o «000» no dicen nada leídos en voz alta: ahí es mejor la descripción («Negrita»).
        var name = tip is not null && text.Count(char.IsLetterOrDigit) < 4 ? tip : text;
        if (!string.IsNullOrWhiteSpace(name)) AutomationProperties.SetName(control, name);
    }

    // Los iconos son letras de una fuente de símbolos (zona de uso privado): no se leen.
    private static bool IsReadable(string text) => text.Any(char.IsLetterOrDigit);

    private static string? TextOf(object? tip) => tip switch
    {
        string s => s,
        ToolTip t => TextOf(t.Content),
        TextBlock b => b.Text,
        _ => null,
    };

    private static string FirstTexts(DependencyObject root)
    {
        var parts = new List<string>();
        Collect(root, parts);
        return string.Join(", ", parts);
    }

    private static void Collect(DependencyObject node, List<string> parts)
    {
        if (node is UIElement { Visibility: not Visibility.Visible }) return;
        if (node is TextBlock text)
        {
            if (IsReadable(text.Text)) parts.Add(text.Text);
            return;
        }
        for (var i = 0; i < VisualTreeHelper.GetChildrenCount(node) && parts.Count < 3; i++)
            Collect(VisualTreeHelper.GetChild(node, i), parts);
    }
}
