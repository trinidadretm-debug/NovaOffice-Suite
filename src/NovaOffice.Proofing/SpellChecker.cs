using System.Collections.Concurrent;
using System.Globalization;
using WeCantSpell.Hunspell;

namespace NovaOffice.Proofing;

public sealed record ProofingLanguage(string Code, string DisplayName, string DictionaryName)
{
    public bool IsSpanish => Code.StartsWith("es", StringComparison.OrdinalIgnoreCase);

    public static readonly IReadOnlyList<ProofingLanguage> All = new[]
    {
        new ProofingLanguage("es-DO", "Español (República Dominicana)", "es_DO"),
        new ProofingLanguage("es-ES", "Español (España)", "es_ES"),
        new ProofingLanguage("en-US", "Inglés (Estados Unidos)", "en_US"),
    };

    public static ProofingLanguage Find(string code) =>
        All.FirstOrDefault(l => string.Equals(l.Code, code, StringComparison.OrdinalIgnoreCase)) ?? All[0];
}

/// <summary>
/// Corrector ortográfico local basado en Hunspell (WeCantSpell.Hunspell, 100 % .NET).
/// Es instantáneo, no usa IA ni internet, y tiene en cuenta el diccionario personal
/// y las palabras ignoradas en la sesión.
/// </summary>
public sealed class SpellChecker
{
    private readonly WordList _words;
    private readonly ConcurrentDictionary<string, bool> _cache = new(StringComparer.Ordinal);
    private readonly ConcurrentDictionary<string, byte> _personal = new(StringComparer.OrdinalIgnoreCase);
    private readonly ConcurrentDictionary<string, byte> _ignored = new(StringComparer.Ordinal);
    private readonly object _suggestGate = new();

    private SpellChecker(ProofingLanguage language, WordList words)
    {
        Language = language;
        _words = words;
    }

    public ProofingLanguage Language { get; }

    public static SpellChecker Load(string dictionariesFolder, ProofingLanguage language)
    {
        var dic = Path.Combine(dictionariesFolder, language.DictionaryName + ".dic");
        var aff = Path.Combine(dictionariesFolder, language.DictionaryName + ".aff");
        if (!File.Exists(dic) || !File.Exists(aff))
            throw new FileNotFoundException($"No se encontró el diccionario {language.DictionaryName}.", dic);
        return new SpellChecker(language, WordList.CreateFromFiles(dic, aff));
    }

    public static Task<SpellChecker> LoadAsync(string dictionariesFolder, ProofingLanguage language) =>
        Task.Run(() => Load(dictionariesFolder, language));

    public void SetPersonalWords(IEnumerable<string> words)
    {
        _personal.Clear();
        foreach (var w in words) _personal[w] = 0;
        _cache.Clear();
    }

    public void AddPersonalWord(string word)
    {
        _personal[word] = 0;
        _cache.Clear();
    }

    /// <summary>"Ignorar todo" durante la sesión.</summary>
    public void Ignore(string word)
    {
        _ignored[word] = 0;
        _cache.TryRemove(word, out _);
    }

    public bool IsCorrect(string word)
    {
        if (word.Length == 0) return true;
        if (_ignored.ContainsKey(word) || _personal.ContainsKey(word)) return true;
        return _cache.GetOrAdd(word, CheckCore);
    }

    private bool CheckCore(string word)
    {
        var normalized = word.Replace('’', '\'');
        if (_words.Check(normalized)) return true;

        // Una palabra al inicio de oración va en mayúscula: se acepta si existe en minúscula.
        if (char.IsUpper(normalized[0]))
        {
            var lower = char.ToLower(normalized[0], CultureInfo.CurrentCulture) + normalized[1..];
            if (_words.Check(lower)) return true;
        }

        // Palabras compuestas con guion (socio-económico): válidas si cada parte lo es.
        if (normalized.Contains('-'))
            return normalized.Split('-', StringSplitOptions.RemoveEmptyEntries).All(p => _words.Check(p) || IsCorrect(p));

        return false;
    }

    public IReadOnlyList<string> Suggest(string word, int max = 8)
    {
        List<string> suggestions;
        lock (_suggestGate)
            suggestions = _words.Suggest(word.Replace('’', '\'')).Take(max * 2).ToList();

        return suggestions
            .Select(s => TextTokenizer.MatchCase(word, s))
            .Distinct(StringComparer.Ordinal)
            .Where(s => s != word)
            .Take(max)
            .ToList();
    }
}
