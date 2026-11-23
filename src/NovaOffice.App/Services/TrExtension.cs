using System.Windows.Data;
using System.Windows.Markup;
using NovaOffice.Core.Localization;

namespace NovaOffice.App.Services;

/// <summary>
/// Uso en XAML: Text="{s:Tr Nav_Home}". Se enlaza al traductor, así que el texto
/// cambia al momento cuando el usuario elige otro idioma.
/// </summary>
[MarkupExtensionReturnType(typeof(object))]
public sealed class TrExtension : MarkupExtension
{
    public TrExtension() { }

    public TrExtension(string key) => Key = key;

    [ConstructorArgument("key")]
    public string Key { get; set; } = "";

    public override object ProvideValue(IServiceProvider serviceProvider)
    {
        var binding = new Binding($"[{Key}]") { Source = Localizer.Instance, Mode = BindingMode.OneWay };
        return binding.ProvideValue(serviceProvider);
    }
}
