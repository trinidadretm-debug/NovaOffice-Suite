using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;

namespace NovaOffice.Core.Storage;

/// <summary>
/// Escritura segura ante cortes de energía.
/// 1) Se escribe el contenido completo en un archivo temporal en la MISMA carpeta.
/// 2) Se fuerza el vaciado al disco (FlushFileBuffers / write-through).
/// 3) Se reemplaza el original con una operación de renombrado atómica de NTFS
///    (MoveFileEx con MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH).
/// Si la luz se va en cualquier momento, en disco queda el archivo original intacto
/// o el nuevo completo; nunca una mezcla. Los temporales huérfanos se limpian al arrancar.
/// </summary>
public static class AtomicFileWriter
{
    public const string TempSuffix = ".novatmp";

    public static async Task WriteAsync(string path, Func<Stream, CancellationToken, Task> writeContent,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(writeContent);
        path = Path.GetFullPath(path);
        var directory = Path.GetDirectoryName(path)!;
        Directory.CreateDirectory(directory);

        var tempPath = Path.Combine(directory, $".{Path.GetFileName(path)}.{Guid.NewGuid():N}{TempSuffix}");
        try
        {
            await using (var stream = new FileStream(tempPath, FileMode.CreateNew, FileAccess.Write, FileShare.None,
                             bufferSize: 81920, FileOptions.WriteThrough | FileOptions.Asynchronous))
            {
                await writeContent(stream, cancellationToken).ConfigureAwait(false);
                await stream.FlushAsync(cancellationToken).ConfigureAwait(false);
                stream.Flush(flushToDisk: true);
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (OperatingSystem.IsWindows()) CopyIdentity(path, tempPath);
            ReplaceDurably(tempPath, path);
        }
        catch
        {
            TryDelete(tempPath);
            throw;
        }
    }

    public static Task WriteAllBytesAsync(string path, ReadOnlyMemory<byte> bytes, CancellationToken cancellationToken = default) =>
        WriteAsync(path, (s, ct) => s.WriteAsync(bytes, ct).AsTask(), cancellationToken);

    public static Task WriteAllTextAsync(string path, string text, CancellationToken cancellationToken = default) =>
        WriteAllBytesAsync(path, System.Text.Encoding.UTF8.GetBytes(text), cancellationToken);

    /// <summary>Copia un archivo existente a un destino usando la misma escritura segura.</summary>
    public static Task CopyAsync(string sourcePath, string destinationPath, CancellationToken cancellationToken = default) =>
        WriteAsync(destinationPath, async (dest, ct) =>
        {
            await using var source = new FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.Read,
                81920, FileOptions.Asynchronous | FileOptions.SequentialScan);
            await source.CopyToAsync(dest, ct).ConfigureAwait(false);
        }, cancellationToken);

    /// <summary>Elimina temporales que quedaron a medias por un apagón. Devuelve cuántos borró.</summary>
    public static int CleanupOrphanTempFiles(string directory, bool recursive = true)
    {
        if (!Directory.Exists(directory)) return 0;
        var count = 0;
        var option = recursive ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        foreach (var file in Directory.EnumerateFiles(directory, "*" + TempSuffix, option))
            if (TryDelete(file)) count++;
        return count;
    }

    /// <summary>
    /// El archivo nuevo ocupa el lugar del original: hereda sus permisos propios, sus atributos y su fecha de
    /// creación. (ReplaceFile de Windows lo haría solo, pero no garantiza el resultado ante un corte de luz.)
    /// </summary>
    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    private static void CopyIdentity(string original, string replacement)
    {
        try
        {
            var from = new FileInfo(original);
            if (!from.Exists) return;
            var to = new FileInfo(replacement);
            const AccessControlSections access = AccessControlSections.Access;
            var security = from.GetAccessControl(access);
            var hasOwnRules = security.AreAccessRulesProtected
                              || security.GetAccessRules(includeExplicit: true, includeInherited: false, typeof(SecurityIdentifier)).Count > 0;
            if (hasOwnRules)
            {
                var copy = new FileSecurity();
                copy.SetSecurityDescriptorSddlForm(security.GetSecurityDescriptorSddlForm(access), access);
                to.SetAccessControl(copy);
            }
            to.CreationTimeUtc = from.CreationTimeUtc;
            const FileAttributes kept = FileAttributes.Hidden | FileAttributes.System | FileAttributes.NotContentIndexed;
            if ((from.Attributes & kept) != 0) to.Attributes |= from.Attributes & kept;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidOperationException or NotSupportedException or SystemException { HResult: unchecked((int)0x80070522) })
        {
            // Hay unidades sin permisos (FAT, algunas de red): guardar el contenido es lo importante.
            AppLog.Warn($"No se pudieron conservar los permisos de {original}", ex);
        }
    }

    private static void ReplaceDurably(string tempPath, string targetPath)
    {
        if (OperatingSystem.IsWindows())
        {
            const uint MOVEFILE_REPLACE_EXISTING = 0x1;
            const uint MOVEFILE_WRITE_THROUGH = 0x8;
            for (var attempt = 1; !MoveFileExW(tempPath, targetPath, MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH); attempt++)
            {
                var error = Marshal.GetLastWin32Error();
                // Acceso denegado o archivo en uso: el antivirus o el indexador suelen soltarlo enseguida.
                if (error is 5 or 32 or 33 && attempt < 8)
                {
                    Thread.Sleep(25 * attempt);
                    continue;
                }
                throw new IOException($"No se pudo reemplazar '{targetPath}': {new Win32Exception(error).Message}",
                    error);
            }
            return;
        }

        File.Move(tempPath, targetPath, overwrite: true);
    }

    private static bool TryDelete(string path)
    {
        try
        {
            if (!File.Exists(path)) return false;
            File.Delete(path);
            return true;
        }
        catch (IOException) { return false; }
        catch (UnauthorizedAccessException) { return false; }
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool MoveFileExW(string lpExistingFileName, string lpNewFileName, uint dwFlags);
}
