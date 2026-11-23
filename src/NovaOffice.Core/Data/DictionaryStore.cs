namespace NovaOffice.Core.Data;

/// <summary>Diccionario personal y lista de reemplazos de autocorrección (compartidos por todos los módulos).</summary>
public sealed class DictionaryStore
{
    private readonly NovaDatabase _db;

    public DictionaryStore(NovaDatabase db) => _db = db;

    public event EventHandler? Changed;

    public IReadOnlyList<string> GetPersonalWords(string language) =>
        _db.Query("SELECT Word FROM PersonalDictionary WHERE Language = $l ORDER BY Word",
            r => r.GetString(0), ("$l", language));

    public void AddPersonalWord(string word, string language)
    {
        word = word.Trim();
        if (word.Length == 0) return;
        _db.Execute("INSERT OR IGNORE INTO PersonalDictionary(Word, Language) VALUES($w, $l)", ("$w", word), ("$l", language));
        Changed?.Invoke(this, EventArgs.Empty);
    }

    public void RemovePersonalWord(string word, string language)
    {
        _db.Execute("DELETE FROM PersonalDictionary WHERE Word = $w AND Language = $l", ("$w", word), ("$l", language));
        Changed?.Invoke(this, EventArgs.Empty);
    }

    public IReadOnlyDictionary<string, string> GetAutoCorrectEntries() =>
        _db.Query("SELECT Wrong, Correct FROM AutoCorrectEntries", r => (r.GetString(0), r.GetString(1)))
            .ToDictionary(x => x.Item1, x => x.Item2, StringComparer.Ordinal);

    public void SetAutoCorrectEntry(string wrong, string correct, bool isBuiltIn = false)
    {
        wrong = wrong.Trim();
        if (wrong.Length == 0) return;
        _db.Execute("""
            INSERT INTO AutoCorrectEntries(Wrong, Correct, IsBuiltIn) VALUES($w, $c, $b)
            ON CONFLICT(Wrong) DO UPDATE SET Correct = excluded.Correct
            """, ("$w", wrong), ("$c", correct), ("$b", isBuiltIn ? 1 : 0));
        Changed?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>
    /// Carga la lista integrada una sola vez por versión: si el usuario borra o cambia una
    /// entrada integrada, su decisión se respeta en los siguientes arranques.
    /// </summary>
    public bool SeedAutoCorrect(IEnumerable<KeyValuePair<string, string>> entries, int version)
    {
        using var connection = _db.Open();
        using var tx = connection.BeginTransaction();
        using (var check = NovaDatabase.Create(connection, "SELECT Value FROM Settings WHERE Key = 'AutoCorrectSeedVersion'"))
        {
            check.Transaction = tx;
            if (check.ExecuteScalar() is string stored && int.TryParse(stored, out var current) && current >= version)
                return false;
        }

        foreach (var (wrong, correct) in entries)
        {
            using var cmd = NovaDatabase.Create(connection,
                "INSERT OR IGNORE INTO AutoCorrectEntries(Wrong, Correct, IsBuiltIn) VALUES($w, $c, 1)",
                ("$w", wrong), ("$c", correct));
            cmd.Transaction = tx;
            cmd.ExecuteNonQuery();
        }

        using (var mark = NovaDatabase.Create(connection,
                   "INSERT INTO Settings(Key, Value) VALUES('AutoCorrectSeedVersion', $v) ON CONFLICT(Key) DO UPDATE SET Value = excluded.Value",
                   ("$v", version.ToString())))
        {
            mark.Transaction = tx;
            mark.ExecuteNonQuery();
        }
        tx.Commit();
        Changed?.Invoke(this, EventArgs.Empty);
        return true;
    }

    public void RemoveAutoCorrectEntry(string wrong)
    {
        _db.Execute("DELETE FROM AutoCorrectEntries WHERE Wrong = $w", ("$w", wrong));
        Changed?.Invoke(this, EventArgs.Empty);
    }
}
