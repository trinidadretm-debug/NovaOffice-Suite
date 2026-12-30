using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using Microsoft.Win32;
using NovaOffice.Core.Data;

namespace NovaOffice.App.Services;

/// <summary>Cambia entre tema claro y oscuro en caliente, incluido el modo "según Windows" y el contraste alto.</summary>
public sealed class ThemeService
{
    private const int ThemeDictionaryIndex = 0;
    private AppTheme _requested = AppTheme.System;
    private bool _highContrast;

    public ThemeService()
    {
        SystemEvents.UserPreferenceChanged += (_, e) =>
        {
            var themeChanged = e.Category == UserPreferenceCategory.General && _requested == AppTheme.System;
            // Contraste alto: se activa, se quita o cambian sus colores.
            var contrastChanged = e.Category is UserPreferenceCategory.Accessibility or UserPreferenceCategory.Color && (_highContrast || SystemParameters.HighContrast);
            if (themeChanged || contrastChanged) Application.Current?.Dispatcher.BeginInvoke(() => Apply(_requested));
        };
    }

    public bool IsDark { get; private set; }

    public void Apply(AppTheme theme)
    {
        _requested = theme;
        _highContrast = SystemParameters.HighContrast;
        IsDark = _highContrast ? Luminance(SystemColors.WindowColor) < 0.5 : theme == AppTheme.Dark || (theme == AppTheme.System && !WindowsUsesLightTheme());
        var source = new Uri($"pack://application:,,,/Themes/{(IsDark ? "Dark" : "Light")}.xaml", UriKind.Absolute);
        var dictionaries = Application.Current.Resources.MergedDictionaries;
        dictionaries[ThemeDictionaryIndex] = _highContrast
            ? HighContrast(SystemColors.WindowColor, SystemColors.WindowTextColor, SystemColors.HighlightColor, SystemColors.HighlightTextColor)
            : new ResourceDictionary { Source = source };

        foreach (Window window in Application.Current.Windows)
            ApplyTitleBar(window);
    }

    private static double Luminance(Color c) => (0.299 * c.R + 0.587 * c.G + 0.114 * c.B) / 255;

    /// <summary>
    /// Con el contraste alto de Windows mandan los colores que eligió el usuario, no los del tema de NovaOffice.
    /// Los bordes y los textos secundarios usan el color del texto: nada queda en gris tenue.
    /// </summary>
    private static ResourceDictionary HighContrast(Color window, Color text, Color highlight, Color highlightText)
    {
        Color Mix(double amount) => Color.FromRgb(
            (byte)(window.R + (text.R - window.R) * amount), (byte)(window.G + (text.G - window.G) * amount), (byte)(window.B + (text.B - window.B) * amount));
        var result = new ResourceDictionary();
        void Set(Color color, params string[] names)
        {
            var brush = new SolidColorBrush(color);
            brush.Freeze();
            foreach (var name in names) result["Brush." + name] = brush;
        }
        Set(window, "Window", "Surface", "SurfaceAlt", "Sidebar", "TabStrip", "StatusBar", "Paper", "SuccessSoft", "WarningSoft", "DangerSoft");
        Set(text, "Text", "TextMuted", "TextFaint", "Border", "BorderStrong", "OnStatusBar", "Success", "Warning", "Danger");
        Set(highlight, "Accent", "AccentHover");
        Set(highlightText, "OnAccent");
        Set(Mix(0.2), "Hover", "AccentSoft");
        Set(Mix(0.3), "Pressed");
        Set(Color.FromArgb(0xCC, window.R, window.G, window.B), "Overlay");
        return result;
    }

    /// <summary>Pinta la barra de título de Windows 10/11 en oscuro cuando corresponde.</summary>
    public void ApplyTitleBar(Window window)
    {
        var handle = new WindowInteropHelper(window).Handle;
        if (handle == IntPtr.Zero) return;
        var value = IsDark ? 1 : 0;
        const int DWMWA_USE_IMMERSIVE_DARK_MODE = 20;
        _ = DwmSetWindowAttribute(handle, DWMWA_USE_IMMERSIVE_DARK_MODE, ref value, sizeof(int));
    }

    private static bool WindowsUsesLightTheme()
    {
        using var key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize");
        return key?.GetValue("AppsUseLightTheme") is not int value || value != 0;
    }

    [DllImport("dwmapi.dll")]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attribute, ref int value, int size);
}
