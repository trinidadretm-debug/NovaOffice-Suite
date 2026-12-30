using System.Reflection;

namespace NovaOffice.App.Services;

/// <summary>La versión sale de Directory.Build.props: un solo sitio que cambiar.</summary>
public static class AppVersion
{
    public static string Label { get; } = "NovaOffice Suite " + (Assembly.GetExecutingAssembly().GetName().Version?.ToString(3) ?? "");
}
