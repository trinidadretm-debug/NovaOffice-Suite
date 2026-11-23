using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using NovaOffice.Core.Storage;

namespace NovaOffice.Core.Versioning;

public sealed record DocumentVersion(string FileName, DateTime SavedAtUtc, long Size)
{
    public DateTime SavedAtLocal => SavedAtUtc.ToLocalTime();
}

public sealed class VersionIndex
{
    public string OriginalPath { get; set; } = "";
    public List<DocumentVersion> Versions { get; set; } = new();
}

/// <summary>
/// Historial local: cada vez que el usuario guarda, se archiva una copia en
/// Versions\{hash-de-la-ruta}\. Se conservan las últimas N (20 por defecto).
/// </summary>
public sealed class VersionHistoryService
{
    private const string IndexName = "index.json";
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };
    private readonly string _root;
    private readonly SemaphoreSlim _gate = new(1, 1);

    public VersionHistoryService(string versionsRoot, int maxVersionsPerDocument = 20)
    {
        _root = versionsRoot;
        MaxVersionsPerDocument = maxVersionsPerDocument;
        Directory.CreateDirectory(_root);
    }

    public int MaxVersionsPerDocument { get; set; }

    /// <summary>Archiva el estado actual (recién guardado) del archivo.</summary>
    public async Task<DocumentVersion> AddVersionAsync(string documentPath, CancellationToken ct = default)
    {
        documentPath = Path.GetFullPath(documentPath);
        await _gate.WaitAsync(ct).ConfigureAwait(false);
        try
        {
            var folder = GetFolder(documentPath);
            Directory.CreateDirectory(folder);
            var index = ReadIndex(folder) ?? new VersionIndex();
            index.OriginalPath = documentPath;

            var now = DateTime.UtcNow;
            var fileName = $"{now:yyyyMMdd-HHmmss-fff}{Path.GetExtension(documentPath)}";
            var target = Path.Combine(folder, fileName);
            await AtomicFileWriter.CopyAsync(documentPath, target, ct).ConfigureAwait(false);

            var version = new DocumentVersion(fileName, now, new FileInfo(target).Length);
            index.Versions.Insert(0, version);

            var excess = index.Versions.Skip(Math.Max(1, MaxVersionsPerDocument)).ToList();
            foreach (var old in excess) index.Versions.Remove(old);

            await AtomicFileWriter.WriteAllTextAsync(Path.Combine(folder, IndexName),
                JsonSerializer.Serialize(index, JsonOptions), ct).ConfigureAwait(false);

            foreach (var old in excess)
            {
                try { File.Delete(Path.Combine(folder, old.FileName)); }
                catch (IOException) { }
            }

            return version;
        }
        finally
        {
            _gate.Release();
        }
    }

    public IReadOnlyList<DocumentVersion> GetVersions(string documentPath)
    {
        var folder = GetFolder(Path.GetFullPath(documentPath));
        var index = ReadIndex(folder);
        if (index is null) return Array.Empty<DocumentVersion>();
        return index.Versions.Where(v => File.Exists(Path.Combine(folder, v.FileName)))
            .OrderByDescending(v => v.SavedAtUtc).ToList();
    }

    public string GetVersionFilePath(string documentPath, DocumentVersion version) =>
        Path.Combine(GetFolder(Path.GetFullPath(documentPath)), version.FileName);

    /// <summary>
    /// Restaura una versión sobre <paramref name="targetPath"/> (por defecto el original).
    /// Antes archiva el estado actual para que la restauración también se pueda deshacer.
    /// </summary>
    public async Task RestoreAsync(string documentPath, DocumentVersion version, string? targetPath = null,
        CancellationToken ct = default)
    {
        documentPath = Path.GetFullPath(documentPath);
        var source = GetVersionFilePath(documentPath, version);
        if (!File.Exists(source)) throw new FileNotFoundException("La versión ya no existe.", source);

        var destination = Path.GetFullPath(targetPath ?? documentPath);

        // Se copia primero la versión elegida a un lugar aparte: al archivar el estado
        // actual, el recorte del historial podría borrar justo la versión más antigua.
        var staging = Path.Combine(_root, $"restore-{Guid.NewGuid():N}{Path.GetExtension(source)}");
        try
        {
            await AtomicFileWriter.CopyAsync(source, staging, ct).ConfigureAwait(false);
            if (string.Equals(destination, documentPath, StringComparison.OrdinalIgnoreCase) && File.Exists(documentPath))
                await AddVersionAsync(documentPath, ct).ConfigureAwait(false);
            await AtomicFileWriter.CopyAsync(staging, destination, ct).ConfigureAwait(false);
        }
        finally
        {
            try { File.Delete(staging); } catch (IOException) { }
        }
    }

    private string GetFolder(string fullPath)
    {
        var hash = SHA1.HashData(Encoding.UTF8.GetBytes(fullPath.ToUpperInvariant()));
        return Path.Combine(_root, Convert.ToHexString(hash)[..16]);
    }

    private static VersionIndex? ReadIndex(string folder)
    {
        var path = Path.Combine(folder, IndexName);
        try
        {
            return File.Exists(path) ? JsonSerializer.Deserialize<VersionIndex>(File.ReadAllText(path), JsonOptions) : null;
        }
        catch (JsonException ex)
        {
            AppLog.Warn($"Índice de versiones dañado: {path}", ex);
            return null;
        }
    }
}
