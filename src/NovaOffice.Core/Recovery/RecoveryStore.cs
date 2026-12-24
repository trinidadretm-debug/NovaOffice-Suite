using System.Security.Cryptography;
using System.Text.Json;
using NovaOffice.Core.Modules;
using NovaOffice.Core.Storage;

namespace NovaOffice.Core.Recovery;

public sealed record RecoverySnapshot(string FileName, DateTime SavedAtUtc, long Size, string Sha256)
{
    public DateTime SavedAtLocal => SavedAtUtc.ToLocalTime();
}

public sealed class RecoveryManifest
{
    public Guid DocumentId { get; set; }
    public string ModuleId { get; set; } = "";
    public string DisplayName { get; set; } = "";
    public string? OriginalPath { get; set; }
    public string Extension { get; set; } = "";
    public List<RecoverySnapshot> Snapshots { get; set; } = new();
}

/// <summary>Documento que quedó en la carpeta de recuperación tras un cierre inesperado.</summary>
public sealed class RecoveredDocument
{
    internal RecoveredDocument(RecoveryManifest manifest, string folder, IReadOnlyList<RecoverySnapshot> validSnapshots)
    {
        Manifest = manifest;
        Folder = folder;
        Snapshots = validSnapshots;
    }

    public RecoveryManifest Manifest { get; }
    public string Folder { get; }
    public Guid DocumentId => Manifest.DocumentId;
    public string ModuleId => Manifest.ModuleId;
    public string DisplayName => Manifest.DisplayName;
    public string? OriginalPath => Manifest.OriginalPath;

    /// <summary>Versiones válidas (verificadas con SHA-256), de la más reciente a la más antigua.</summary>
    public IReadOnlyList<RecoverySnapshot> Snapshots { get; }

    public RecoverySnapshot Latest => Snapshots[0];

    public string GetSnapshotPath(RecoverySnapshot snapshot) => Path.Combine(Folder, snapshot.FileName);
}

/// <summary>
/// Carpeta de recuperación: Recovery\{id}\manifest.json + instantáneas fechadas.
/// La instantánea se escribe primero y el manifiesto después, ambos de forma atómica,
/// de modo que el manifiesto sólo lista instantáneas completas.
/// </summary>
public sealed class RecoveryStore
{
    private const string ManifestName = "manifest.json";
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };
    private readonly string _root;
    private readonly SemaphoreSlim _gate = new(1, 1);

    public RecoveryStore(string recoveryRoot, int snapshotsPerDocument = 10)
    {
        _root = recoveryRoot;
        SnapshotsPerDocument = snapshotsPerDocument;
        Directory.CreateDirectory(_root);
    }

    public int SnapshotsPerDocument { get; set; }

    public async Task<RecoverySnapshot> SaveSnapshotAsync(IRecoverableDocument document, CancellationToken ct = default)
    {
        await _gate.WaitAsync(ct).ConfigureAwait(false);
        try
        {
            var folder = GetFolder(document.DocumentId);
            Directory.CreateDirectory(folder);
            var manifest = ReadManifest(folder) ?? new RecoveryManifest { DocumentId = document.DocumentId };
            manifest.ModuleId = document.ModuleId;
            manifest.DisplayName = document.DisplayName;
            manifest.OriginalPath = document.FilePath;
            manifest.Extension = document.SnapshotExtension;

            var now = DateTime.UtcNow;
            var fileName = $"{now:yyyyMMdd-HHmmss-fff}{document.SnapshotExtension}";
            var snapshotPath = Path.Combine(folder, fileName);

            long size = 0;
            string hash = "";
            await AtomicFileWriter.WriteAsync(snapshotPath, async (stream, token) =>
            {
                using var buffer = new MemoryStream();
                await document.WriteSnapshotAsync(buffer, token).ConfigureAwait(false);
                buffer.Position = 0;
                hash = Convert.ToHexString(SHA256.HashData(buffer));
                size = buffer.Length;
                buffer.Position = 0;
                await buffer.CopyToAsync(stream, token).ConfigureAwait(false);
            }, ct).ConfigureAwait(false);

            var snapshot = new RecoverySnapshot(fileName, now, size, hash);
            manifest.Snapshots.Insert(0, snapshot);

            var excess = manifest.Snapshots.Skip(Math.Max(1, SnapshotsPerDocument)).ToList();
            foreach (var old in excess)
            {
                manifest.Snapshots.Remove(old);
            }

            await WriteManifestAsync(folder, manifest, ct).ConfigureAwait(false);

            foreach (var old in excess)
                TryDeleteFile(Path.Combine(folder, old.FileName));

            return snapshot;
        }
        finally
        {
            _gate.Release();
        }
    }

    /// <summary>Lista los documentos recuperables, verificando la integridad de cada instantánea.</summary>
    public IReadOnlyList<RecoveredDocument> GetRecoverableDocuments(IEnumerable<Guid>? excludeOpenDocuments = null)
    {
        var exclude = excludeOpenDocuments?.ToHashSet() ?? new HashSet<Guid>();
        var result = new List<RecoveredDocument>();
        if (!Directory.Exists(_root)) return result;

        foreach (var folder in Directory.EnumerateDirectories(_root))
        {
            var manifest = ReadManifest(folder);
            if (manifest is null || exclude.Contains(manifest.DocumentId)) continue;

            var valid = manifest.Snapshots
                .Where(s => IsSnapshotValid(Path.Combine(folder, s.FileName), s))
                .OrderByDescending(s => s.SavedAtUtc)
                .ToList();

            if (valid.Count > 0)
                result.Add(new RecoveredDocument(manifest, folder, valid));
        }

        return result.OrderByDescending(d => d.Latest.SavedAtUtc).ToList();
    }

    /// <summary>Borra la recuperación de un documento (al cerrarlo bien o al descartarlo).</summary>
    public void Discard(Guid documentId)
    {
        var folder = GetFolder(documentId);
        try
        {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
        catch (IOException ex) { AppLog.Warn($"No se pudo borrar la recuperación {documentId}", ex); }
        catch (UnauthorizedAccessException ex) { AppLog.Warn($"No se pudo borrar la recuperación {documentId}", ex); }
    }

    /// <summary>Elimina carpetas sin manifiesto válido y temporales huérfanos.</summary>
    public int CleanupCorruptEntries()
    {
        var removed = AtomicFileWriter.CleanupOrphanTempFiles(_root);
        foreach (var folder in Directory.EnumerateDirectories(_root))
        {
            // Un apagón entre la copia y su manifiesto, o un manifiesto dañado, no debe costar el documento:
            // las copias se escriben enteras o no se escriben, así que se puede rehacer la lista.
            if (ReadManifest(folder) is not null || TryRebuildManifest(folder)) continue;
            try { Directory.Delete(folder, true); removed++; }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
        return removed;
    }

    private static bool TryRebuildManifest(string folder)
    {
        try
        {
            var manifestPath = Path.Combine(folder, ManifestName);
            if (File.Exists(manifestPath))
                using (File.OpenRead(manifestPath)) { } // si está bloqueado por otro programa, se deja como está
            var files = new DirectoryInfo(folder).GetFiles()
                .Where(f => f.Length > 0 && KnownModules.FindByExtension(f.Extension) is not null)
                .OrderByDescending(f => f.Name, StringComparer.Ordinal).ToList();
            if (files.Count == 0) return false;
            var extension = files[0].Extension;
            var manifest = new RecoveryManifest
            {
                DocumentId = Guid.TryParseExact(Path.GetFileName(folder), "N", out var id) ? id : Guid.NewGuid(),
                ModuleId = KnownModules.FindByExtension(extension)!.Id,
                DisplayName = "Documento recuperado",
                Extension = extension,
            };
            foreach (var f in files.Where(f => f.Extension == extension))
            {
                using var stream = f.OpenRead();
                manifest.Snapshots.Add(new RecoverySnapshot(f.Name, f.LastWriteTimeUtc, f.Length, Convert.ToHexString(SHA256.HashData(stream))));
            }
            File.WriteAllText(manifestPath, JsonSerializer.Serialize(manifest, JsonOptions));
            AppLog.Warn($"Se rehizo el manifiesto de recuperación de {folder}");
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return true; // no se puede leer ahora: se conserva para el próximo arranque
        }
    }

    private string GetFolder(Guid id) => Path.Combine(_root, id.ToString("N"));

    private static bool IsSnapshotValid(string path, RecoverySnapshot snapshot)
    {
        try
        {
            var info = new FileInfo(path);
            if (!info.Exists || info.Length != snapshot.Size) return false;
            using var stream = info.OpenRead();
            return string.Equals(Convert.ToHexString(SHA256.HashData(stream)), snapshot.Sha256, StringComparison.OrdinalIgnoreCase);
        }
        catch (IOException) { return false; }
        catch (UnauthorizedAccessException) { return false; }
    }

    private static RecoveryManifest? ReadManifest(string folder)
    {
        var path = Path.Combine(folder, ManifestName);
        try
        {
            if (!File.Exists(path)) return null;
            return JsonSerializer.Deserialize<RecoveryManifest>(File.ReadAllText(path), JsonOptions);
        }
        catch (JsonException ex)
        {
            AppLog.Warn($"Manifiesto de recuperación dañado: {path}", ex);
            return null;
        }
        catch (IOException) { return null; }
    }

    private static Task WriteManifestAsync(string folder, RecoveryManifest manifest, CancellationToken ct) =>
        AtomicFileWriter.WriteAllTextAsync(Path.Combine(folder, ManifestName),
            JsonSerializer.Serialize(manifest, JsonOptions), ct);

    private static void TryDeleteFile(string path)
    {
        try { File.Delete(path); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
}
