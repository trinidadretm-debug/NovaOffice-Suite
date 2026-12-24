using Microsoft.Data.Sqlite;
using NovaOffice.Core.Storage;

namespace NovaOffice.Core.Data;

/// <summary>
/// Base de datos SQLite local. Modo WAL + synchronous=FULL: una transacción confirmada
/// sobrevive a un corte de energía y una a medias se descarta sin dañar la base.
/// </summary>
public sealed class NovaDatabase
{
    private const int SchemaVersion = 1;
    private readonly string _connectionString;

    public NovaDatabase(string databaseFile)
    {
        _connectionString = new SqliteConnectionStringBuilder
        {
            DataSource = databaseFile,
            Mode = SqliteOpenMode.ReadWriteCreate,
            Cache = SqliteCacheMode.Private,
            Pooling = true,
        }.ToString();
        try
        {
            Migrate();
        }
        catch (SqliteException ex) when (ex.SqliteErrorCode is 11 or 26) // SQLITE_CORRUPT, SQLITE_NOTADB
        {
            // Configuración dañada: se aparta (no se borra) y se empieza con una nueva. Sin esto, la suite no arrancaría.
            AppLog.Error("La base de datos local está dañada; se crea una nueva", ex);
            SqliteConnection.ClearAllPools();
            var suffix = $".danada-{DateTime.Now:yyyyMMdd-HHmmss}";
            foreach (var file in new[] { databaseFile, databaseFile + "-wal", databaseFile + "-shm" })
                if (File.Exists(file)) File.Move(file, file + suffix, overwrite: true);
            Migrate();
        }
    }

    public SqliteConnection Open()
    {
        var connection = new SqliteConnection(_connectionString);
        try
        {
            connection.Open();
            using var pragma = connection.CreateCommand();
            pragma.CommandText = "PRAGMA synchronous=FULL; PRAGMA foreign_keys=ON; PRAGMA busy_timeout=3000;";
            pragma.ExecuteNonQuery();
            return connection;
        }
        catch
        {
            connection.Dispose(); // si no, el archivo queda bloqueado y no se puede apartar uno dañado
            throw;
        }
    }

    public int Execute(string sql, params (string Name, object? Value)[] parameters)
    {
        using var connection = Open();
        using var command = Create(connection, sql, parameters);
        return command.ExecuteNonQuery();
    }

    public object? Scalar(string sql, params (string Name, object? Value)[] parameters)
    {
        using var connection = Open();
        using var command = Create(connection, sql, parameters);
        return command.ExecuteScalar();
    }

    public List<T> Query<T>(string sql, Func<SqliteDataReader, T> map, params (string Name, object? Value)[] parameters)
    {
        using var connection = Open();
        using var command = Create(connection, sql, parameters);
        using var reader = command.ExecuteReader();
        var list = new List<T>();
        while (reader.Read()) list.Add(map(reader));
        return list;
    }

    public static SqliteCommand Create(SqliteConnection connection, string sql, params (string Name, object? Value)[] parameters)
    {
        var command = connection.CreateCommand();
        command.CommandText = sql;
        foreach (var (name, value) in parameters)
            command.Parameters.AddWithValue(name, value ?? DBNull.Value);
        return command;
    }

    private void Migrate()
    {
        using var connection = Open();
        using (var wal = connection.CreateCommand())
        {
            wal.CommandText = "PRAGMA journal_mode=WAL;";
            wal.ExecuteNonQuery();
        }

        using var versionCmd = connection.CreateCommand();
        versionCmd.CommandText = "PRAGMA user_version;";
        var current = Convert.ToInt32(versionCmd.ExecuteScalar());
        if (current >= SchemaVersion) return;

        using var tx = connection.BeginTransaction();
        using (var cmd = connection.CreateCommand())
        {
            cmd.Transaction = tx;
            cmd.CommandText = """
                CREATE TABLE IF NOT EXISTS Settings (
                    Key   TEXT PRIMARY KEY,
                    Value TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS RecentDocuments (
                    Path          TEXT PRIMARY KEY COLLATE NOCASE,
                    ModuleId      TEXT NOT NULL,
                    DisplayName   TEXT NOT NULL,
                    LastOpenedUtc TEXT NOT NULL,
                    Pinned        INTEGER NOT NULL DEFAULT 0
                );
                CREATE TABLE IF NOT EXISTS Templates (
                    Id          TEXT PRIMARY KEY,
                    Name        TEXT NOT NULL,
                    ModuleId    TEXT NOT NULL,
                    Category    TEXT NOT NULL,
                    Description TEXT NOT NULL,
                    FilePath    TEXT NULL,
                    IsBuiltIn   INTEGER NOT NULL DEFAULT 0,
                    SortOrder   INTEGER NOT NULL DEFAULT 0
                );
                CREATE TABLE IF NOT EXISTS PersonalDictionary (
                    Word     TEXT NOT NULL,
                    Language TEXT NOT NULL,
                    PRIMARY KEY (Word, Language)
                );
                CREATE TABLE IF NOT EXISTS AutoCorrectEntries (
                    Wrong     TEXT PRIMARY KEY,
                    Correct   TEXT NOT NULL,
                    IsBuiltIn INTEGER NOT NULL DEFAULT 0
                );
                """;
            cmd.ExecuteNonQuery();
            cmd.CommandText = $"PRAGMA user_version = {SchemaVersion};";
            cmd.ExecuteNonQuery();
        }
        tx.Commit();
    }
}
