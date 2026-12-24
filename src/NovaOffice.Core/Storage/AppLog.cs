namespace NovaOffice.Core.Storage;

/// <summary>Registro local sencillo (un archivo por día) para diagnosticar fallos sin internet.</summary>
public static class AppLog
{
    private static readonly object Gate = new();
    private static string? _directory;

    public static void Initialize(string logsDirectory)
    {
        _directory = logsDirectory;
        Directory.CreateDirectory(logsDirectory);
        foreach (var old in Directory.EnumerateFiles(logsDirectory, "novaoffice-*.log")
                     .Where(f => File.GetLastWriteTimeUtc(f) < DateTime.UtcNow.AddDays(-14)))
        {
            try { File.Delete(old); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }
    }

    public static void Info(string message) => Write("INFO", message, null);
    public static void Warn(string message, Exception? ex = null) => Write("WARN", message, ex);
    public static void Error(string message, Exception? ex = null) => Write("ERROR", message, ex);

    private static void Write(string level, string message, Exception? ex)
    {
        if (_directory is null) return;
        var line = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} [{level}] {message}{(ex is null ? "" : Environment.NewLine + ex)}{Environment.NewLine}";
        try
        {
            lock (Gate)
                File.AppendAllText(Path.Combine(_directory, $"novaoffice-{DateTime.Now:yyyyMMdd}.log"), line);
        }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
}
