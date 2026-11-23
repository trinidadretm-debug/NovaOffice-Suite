namespace NovaOffice.Core.Storage;

/// <summary>
/// Carpetas locales de la suite. Todo vive en %LOCALAPPDATA%\NovaOffice para que
/// funcione sin conexión y sin permisos de administrador.
/// </summary>
public sealed class AppPaths
{
    public AppPaths(string root)
    {
        Root = Path.GetFullPath(root);
        Recovery = Path.Combine(Root, "Recovery");
        Versions = Path.Combine(Root, "Versions");
        Templates = Path.Combine(Root, "Templates");
        Logs = Path.Combine(Root, "Logs");
        DatabaseFile = Path.Combine(Root, "novaoffice.db");
        SessionLockFile = Path.Combine(Root, "session.lock");

        foreach (var dir in new[] { Root, Recovery, Versions, Templates, Logs })
            Directory.CreateDirectory(dir);
    }

    public string Root { get; }
    public string Recovery { get; }
    public string Versions { get; }
    public string Templates { get; }
    public string Logs { get; }
    public string DatabaseFile { get; }
    public string SessionLockFile { get; }

    /// <summary>
    /// Carpeta de datos predeterminada. Si existe la variable de entorno NOVAOFFICE_DATA_DIR
    /// se usa esa (modo portátil en una memoria USB, o pruebas aisladas).
    /// </summary>
    public static AppPaths CreateDefault()
    {
        var overrideDir = Environment.GetEnvironmentVariable("NOVAOFFICE_DATA_DIR");
        return new AppPaths(!string.IsNullOrWhiteSpace(overrideDir)
            ? overrideDir
            : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NovaOffice"));
    }
}
