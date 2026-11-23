namespace NovaOffice.Pdf;

/// <summary>
/// Estado del PDF guardado para deshacer. Los recientes quedan en memoria; los antiguos se pasan a un
/// archivo temporal que Windows borra solo al cerrarse (también si la aplicación termina de golpe).
/// </summary>
internal sealed class PdfSnapshot : IDisposable
{
    private byte[]? _bytes;
    private FileStream? _file;

    public PdfSnapshot(byte[] bytes)
    {
        _bytes = bytes;
        Length = bytes.Length;
    }

    public long Length { get; }
    public bool InMemory => _bytes is not null;

    public byte[] Get()
    {
        if (_bytes is not null) return _bytes;
        if (_file is null) throw new ObjectDisposedException(nameof(PdfSnapshot));
        var data = new byte[Length];
        _file.Position = 0;
        _file.ReadExactly(data);
        return data;
    }

    /// <summary>Pasa los bytes a disco y libera la memoria. Si no se puede escribir, se quedan en memoria.</summary>
    public void Spill(string directory)
    {
        if (_bytes is null) return;
        try
        {
            Directory.CreateDirectory(directory);
            var file = new FileStream(Path.Combine(directory, Guid.NewGuid().ToString("N") + ".tmp"), FileMode.CreateNew,
                FileAccess.ReadWrite, FileShare.None, 1 << 16, FileOptions.DeleteOnClose);
            file.Write(_bytes);
            file.Flush();
            _file = file;
            _bytes = null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
        }
    }

    public void Dispose()
    {
        _file?.Dispose();
        _file = null;
        _bytes = null;
    }
}

/// <summary>Almacén de estados de deshacer de un documento con un límite de memoria.</summary>
internal sealed class PdfUndoStore : IDisposable
{
    private readonly List<PdfSnapshot> _snapshots = new();
    private readonly string _directory;

    public PdfUndoStore(long memoryBudget = 192L * 1024 * 1024, string? directory = null)
    {
        MemoryBudget = memoryBudget;
        _directory = directory ?? Path.Combine(Path.GetTempPath(), "NovaOffice", "deshacer");
    }

    public long MemoryBudget { get; }

    public PdfSnapshot Add(byte[] bytes)
    {
        var snapshot = new PdfSnapshot(bytes);
        _snapshots.Add(snapshot);
        return snapshot;
    }

    /// <summary>Pasa a disco los estados más antiguos hasta quedar dentro del límite (nunca el actual).</summary>
    public void Trim(PdfSnapshot? current)
    {
        var used = _snapshots.Where(s => s.InMemory && s != current).Sum(s => s.Length);
        foreach (var snapshot in _snapshots)
        {
            if (used <= MemoryBudget) break;
            if (!snapshot.InMemory || snapshot == current) continue;
            snapshot.Spill(_directory);
            if (!snapshot.InMemory) used -= snapshot.Length;
        }
    }

    public int InMemoryCount => _snapshots.Count(s => s.InMemory);

    public void Dispose()
    {
        foreach (var snapshot in _snapshots) snapshot.Dispose();
        _snapshots.Clear();
    }
}
