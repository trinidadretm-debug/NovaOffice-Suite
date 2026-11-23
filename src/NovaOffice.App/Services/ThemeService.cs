using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using Microsoft.Win32;
using NovaOffice.Core.Data;

namespace NovaOffice.App.Services;

/// <summary>Cambia entre tema claro y oscuro en caliente, incluido el modo "según Windows".</summary>
public sealed class ThemeService
{
    private const int ThemeDictionaryIndex = 0;
    private AppTheme _requested = AppTheme.System;

    public ThemeService()
    {
        SystemEvents.UserPreferenceChanged += (_, e) =>
        {
            if (e.Category == UserPreferenceCategory.General && _requested == AppTheme.System)
                Application.Current?.Dispatcher.BeginInvoke(() => Apply(AppTheme.System));
        };
    }

    public bool IsDark { get; private set; }

    public void Apply(AppTheme theme)
    {
        _requested = theme;
        IsDark = theme == AppTheme.Dark || (theme == AppTheme.System && !WindowsUsesLightTheme());
        var source = new Uri($"pack://application:,,,/Themes/{(IsDark ? "Dark" : "Light")}.xaml", UriKind.Absolute);
        var dictionaries = Application.Current.Resources.MergedDictionaries;
        dictionaries[ThemeDictionaryIndex] = new ResourceDictionary { Source = source };

        foreach (Window window in Application.Current.Windows)
            ApplyTitleBar(window);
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
