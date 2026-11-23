using System.Globalization;

namespace NovaOffice.Core.Data;

public sealed record RecentDocument(string Path, string ModuleId, string DisplayName, DateTime LastOpenedUtc, bool Pinned)
{
    public bool Exists => File.Exists(Path);
    public string Folder => System.IO.Path.GetDirectoryName(Path) ?? "";
    public DateTime LastOpenedLocal => LastOpenedUtc.ToLocalTime();
}

public sealed class RecentDocumentsService
{
    private readonly NovaDatabase _db;

    public RecentDocumentsService(NovaDatabase db) => _db = db;

    public event EventHandler? Changed;

    public void Touch(string path, string moduleId)
    {
        path = System.IO.Path.GetFullPath(path);
        _db.Execute("""
            INSERT INTO RecentDocuments(Path, ModuleId, DisplayName, LastOpenedUtc, Pinned)
            VALUES($p, $m, $n, $t, 0)
            ON CONFLICT(Path) DO UPDATE SET ModuleId = excluded.ModuleId,
                DisplayName = excluded.DisplayName, LastOpenedUtc = excluded.LastOpenedUtc
            """,
            ("$p", path), ("$m", moduleId), ("$n", System.IO.Path.GetFileName(path)),
            ("$t", DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture)));
        Trim(200);
        Changed?.Invoke(this, EventArgs.Empty);
    }

    public IReadOnlyList<RecentDocument> GetRecent(int limit = 50) =>
        _db.Query("""
            SELECT Path, ModuleId, DisplayName, LastOpenedUtc, Pinned FROM RecentDocuments
            ORDER BY Pinned DESC, LastOpenedUtc DESC LIMIT $l
            """,
            r => new RecentDocument(r.GetString(0), r.GetString(1), r.GetString(2),
                DateTime.Parse(r.GetString(3), CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind),
                r.GetInt64(4) != 0),
            ("$l", limit));

    public void SetPinned(string path, bool pinned)
    {
        _db.Execute("UPDATE RecentDocuments SET Pinned = $v WHERE Path = $p", ("$v", pinned ? 1 : 0), ("$p", path));
        Changed?.Invoke(this, EventArgs.Empty);
    }

    public void Remove(string path)
    {
        _db.Execute("DELETE FROM RecentDocuments WHERE Path = $p", ("$p", path));
        Changed?.Invoke(this, EventArgs.Empty);
    }

    public void ClearUnpinned()
    {
        _db.Execute("DELETE FROM RecentDocuments WHERE Pinned = 0");
        Changed?.Invoke(this, EventArgs.Empty);
    }

    private void Trim(int keep) =>
        _db.Execute("""
            DELETE FROM RecentDocuments WHERE Pinned = 0 AND Path NOT IN (
                SELECT Path FROM RecentDocuments WHERE Pinned = 0 ORDER BY LastOpenedUtc DESC LIMIT $k)
            """, ("$k", keep));
}
