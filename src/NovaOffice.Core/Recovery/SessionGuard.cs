using System.Diagnostics;
using System.Globalization;

namespace NovaOffice.Core.Recovery;

/// <summary>
/// Detecta cierres inesperados (apagón, cuelgue, Windows forzado) mediante un archivo
/// "session.lock" que se crea al arrancar y se borra al salir con normalidad.
/// </summary>
public sealed class SessionGuard : IDisposable
{
    private readonly string _lockFile;
    private bool _ended;

    public SessionGuard(string lockFile)
    {
        _lockFile = lockFile;
        PreviousSessionEndedUnexpectedly = DetectUncleanShutdown(out var previousStart);
        PreviousSessionStartedLocal = previousStart;

        var content = string.Join('|', Environment.ProcessId.ToString(CultureInfo.InvariantCulture),
            DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture));
        File.WriteAllText(_lockFile, content);
    }

    public bool PreviousSessionEndedUnexpectedly { get; }
    public DateTime? PreviousSessionStartedLocal { get; }

    /// <summary>Marca el cierre como limpio.</summary>
    public void EndCleanly()
    {
        if (_ended) return;
        _ended = true;
        try { File.Delete(_lockFile); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }

    public void Dispose() => EndCleanly();

    private bool DetectUncleanShutdown(out DateTime? previousStartLocal)
    {
        previousStartLocal = null;
        if (!File.Exists(_lockFile)) return false;

        try
        {
            var parts = File.ReadAllText(_lockFile).Split('|');
            if (parts.Length == 2 && DateTime.TryParse(parts[1], CultureInfo.InvariantCulture,
                    DateTimeStyles.RoundtripKind, out var started))
                previousStartLocal = started.ToLocalTime();

            if (parts.Length >= 1 && int.TryParse(parts[0], out var pid) && pid != Environment.ProcessId
                && IsNovaOfficeProcessAlive(pid, previousStartLocal))
                return false; // otra instancia sigue viva: no es un cierre inesperado
        }
        catch (IOException) { }

        return true;
    }

    private static bool IsNovaOfficeProcessAlive(int pid, DateTime? startedLocal)
    {
        try
        {
            using var process = Process.GetProcessById(pid);
            if (process.HasExited) return false;
            // Tras un reinicio Windows puede reutilizar el PID: comparamos la hora de arranque.
            return startedLocal is null || Math.Abs((process.StartTime - startedLocal.Value).TotalSeconds) < 5;
        }
        catch (ArgumentException) { return false; }
        catch (InvalidOperationException) { return false; }
        catch (System.ComponentModel.Win32Exception) { return false; }
    }
}
