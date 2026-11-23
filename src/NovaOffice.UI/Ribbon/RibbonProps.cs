using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;

namespace NovaOffice.UI.Ribbon;

/// <summary>Propiedades adjuntas y comportamientos de la cinta.</summary>
public static class RibbonProps
{
    /// <summary>Marca un botón como "activo" (negrita activada, alineación actual…) sin convertirlo en ToggleButton.</summary>
    public static readonly DependencyProperty IsActiveProperty = DependencyProperty.RegisterAttached(
        "IsActive", typeof(bool), typeof(RibbonProps), new PropertyMetadata(false));

    public static bool GetIsActive(DependencyObject o) => (bool)o.GetValue(IsActiveProperty);
    public static void SetIsActive(DependencyObject o, bool value) => o.SetValue(IsActiveProperty, value);

    /// <summary>Si es true, al hacer clic se despliega el ContextMenu del botón (menús desplegables).</summary>
    public static readonly DependencyProperty OpensMenuProperty = DependencyProperty.RegisterAttached(
        "OpensMenu", typeof(bool), typeof(RibbonProps), new PropertyMetadata(false, OnOpensMenuChanged));

    public static bool GetOpensMenu(DependencyObject o) => (bool)o.GetValue(OpensMenuProperty);
    public static void SetOpensMenu(DependencyObject o, bool value) => o.SetValue(OpensMenuProperty, value);

    private static void OnOpensMenuChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
    {
        if (d is not ButtonBase button) return;
        button.Click -= OpenMenu;
        if ((bool)e.NewValue) button.Click += OpenMenu;
    }

    private static void OpenMenu(object sender, RoutedEventArgs e)
    {
        if (sender is not FrameworkElement { ContextMenu: { } menu } element) return;
        menu.PlacementTarget = element;
        menu.Placement = PlacementMode.Bottom;
        menu.DataContext = element.DataContext;
        menu.IsOpen = true;
    }
}

/// <summary>Elige cómo dibujar el icono de un botón: glifo (texto), geometría o contenido libre.</summary>
public sealed class IconTemplateSelector : DataTemplateSelector
{
    public static readonly IconTemplateSelector Instance = new();

    public override DataTemplate? SelectTemplate(object item, DependencyObject container)
    {
        var element = container as FrameworkElement;
        return item switch
        {
            string => element?.TryFindResource("Icon.Glyph") as DataTemplate,
            System.Windows.Media.Geometry => element?.TryFindResource("Icon.Geometry") as DataTemplate,
            _ => null,
        };
    }
}
