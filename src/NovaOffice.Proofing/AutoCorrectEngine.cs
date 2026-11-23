using System.Globalization;

namespace NovaOffice.Proofing;

public sealed class AutoCorrectOptions
{
    public bool Enabled { get; set; } = true;
    public bool CapitalizeSentences { get; set; } = true;
    public bool FixDoubleSpaces { get; set; } = true;
    public bool FixAccents { get; set; } = true;
    public bool FixTwoInitialCaps { get; set; } = true;
    public bool UseReplacementList { get; set; } = true;
}

/// <summary>Reemplazo a aplicar sobre el texto del párrafo antes del cursor.</summary>
public sealed record AutoCorrection(int Start, int Length, string Original, string Replacement, string Reason);

/// <summary>
/// Autocorrección mientras se escribe. Es lógica pura (sin interfaz) para poder probarla:
/// el editor le pasa el texto del párrafo hasta el cursor en el momento en que el usuario
/// termina una palabra (espacio o signo de puntuación) y aplica el reemplazo que devuelve.
/// </summary>
public sealed class AutoCorrectEngine
{
    private static readonly HashSet<string> Abbreviations = new(StringComparer.OrdinalIgnoreCase)
    {
        "sr", "sra", "srta", "dr", "dra", "lic", "ing", "arq", "prof", "etc", "pág", "págs", "núm", "no", "ej",
        "vs", "ud", "uds", "av", "c", "aprox", "tel", "art", "cap", "fig", "mr", "mrs", "ms", "e.g", "i.e", "approx",
    };

    private readonly Func<string, bool> _isCorrect;
    private readonly Func<string, IReadOnlyList<string>> _suggest;
    private readonly Func<IReadOnlyDictionary<string, string>> _replacements;

    public AutoCorrectEngine(Func<string, bool> isCorrect, Func<string, IReadOnlyList<string>> suggest,
        Func<IReadOnlyDictionary<string, string>> replacements, AutoCorrectOptions options)
    {
        _isCorrect = isCorrect;
        _suggest = suggest;
        _replacements = replacements;
        Options = options;
    }

    public AutoCorrectOptions Options { get; }

    /// <summary>Indica si un espacio recién tecleado debe descartarse (doble espacio).</summary>
    public bool ShouldSuppressSpace(string textBeforeCaret) =>
        Options.Enabled && Options.FixDoubleSpaces && textBeforeCaret.Length > 0 && textBeforeCaret[^1] == ' ';

    public static bool IsWordTerminator(char c) =>
        char.IsWhiteSpace(c) || c is '.' or ',' or ';' or ':' or '!' or '?' or ')' or ']' or '}' or '"' or '»' or '…';

    /// <summary>
    /// Se llama justo antes de insertar un terminador. <paramref name="textBeforeCaret"/> es el texto
    /// del párrafo hasta el cursor (sin el terminador). Devuelve null si no hay nada que corregir.
    /// </summary>
    public AutoCorrection? OnWordCompleted(string textBeforeCaret)
    {
        if (!Options.Enabled || textBeforeCaret.Length == 0) return null;

        // 1) Fragmento completo desde el último espacio: permite reemplazos con símbolos ("(c)" → "©").
        var chunkStart = textBeforeCaret.Length;
        while (chunkStart > 0 && !char.IsWhiteSpace(textBeforeCaret[chunkStart - 1])) chunkStart--;
        var chunk = textBeforeCaret[chunkStart..];
        if (chunk.Length == 0 || TextTokenizer.LooksLikeUrlOrEmail(chunk)) return null;

        if (Options.UseReplacementList && TryReplacement(chunk, out var chunkReplacement))
        {
            if (Options.CapitalizeSentences && char.IsLower(chunkReplacement[0]) && IsSentenceStart(textBeforeCaret, chunkStart))
                chunkReplacement = char.ToUpper(chunkReplacement[0], CultureInfo.CurrentCulture) + chunkReplacement[1..];
            return new AutoCorrection(chunkStart, chunk.Length, chunk, chunkReplacement, "Lista de reemplazos");
        }

        // 2) Última palabra.
        var wordEnd = textBeforeCaret.Length;
        var wordStart = wordEnd;
        while (wordStart > 0 && (char.IsLetter(textBeforeCaret[wordStart - 1]) || IsJoiner(textBeforeCaret, wordStart - 1)))
            wordStart--;
        if (wordStart == wordEnd) return null;
        if (wordStart > 0 && char.IsDigit(textBeforeCaret[wordStart - 1])) return null;

        var original = textBeforeCaret[wordStart..wordEnd];
        var word = original;
        var reason = "";

        if (Options.UseReplacementList && TryReplacement(word, out var replaced))
        {
            word = replaced;
            reason = "Lista de reemplazos";
        }
        else if (Options.FixTwoInitialCaps && HasTwoInitialCaps(word))
        {
            word = word[0] + word[1..].ToLower(CultureInfo.CurrentCulture);
            reason = "DOs MAyúsculas iniciales";
        }
        else if (Options.FixAccents && word.Length > 2 && !_isCorrect(word) && TryAccentFix(word, out var accented))
        {
            word = accented;
            reason = "Tilde";
        }

        if (Options.CapitalizeSentences && char.IsLower(word[0]) && IsSentenceStart(textBeforeCaret, wordStart))
        {
            word = char.ToUpper(word[0], CultureInfo.CurrentCulture) + word[1..];
            reason = reason.Length == 0 ? "Mayúscula al inicio de oración" : reason + " y mayúscula inicial";
        }

        return word == original ? null : new AutoCorrection(wordStart, original.Length, original, word, reason);
    }

    private bool TryReplacement(string key, out string replacement)
    {
        var list = _replacements();
        if (list.TryGetValue(key, out replacement!)) return true;
        var lower = key.ToLower(CultureInfo.CurrentCulture);
        if (lower != key && list.TryGetValue(lower, out var found))
        {
            replacement = TextTokenizer.MatchCase(key, found);
            return true;
        }
        replacement = "";
        return false;
    }

    /// <summary>
    /// Corrige la tilde sólo cuando es inequívoco: la palabra no existe y, entre las primeras
    /// sugerencias, hay exactamente una que difiere únicamente en tildes (recomendo → recomendó).
    /// </summary>
    private bool TryAccentFix(string word, out string fixedWord)
    {
        var bare = TextTokenizer.RemoveDiacritics(word);
        // Debe cambiar alguna tilde; un cambio sólo de mayúsculas (pérez → Pérez) no cuenta.
        var candidates = _suggest(word).Take(6)
            .Where(s => s.Length == word.Length
                        && !string.Equals(s, word, StringComparison.OrdinalIgnoreCase)
                        && string.Equals(TextTokenizer.RemoveDiacritics(s), bare, StringComparison.OrdinalIgnoreCase))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();
        fixedWord = candidates.Count == 1 ? TextTokenizer.MatchCase(word, candidates[0]) : word;
        return candidates.Count == 1;
    }

    private static bool HasTwoInitialCaps(string word) =>
        word.Length > 2 && char.IsUpper(word[0]) && char.IsUpper(word[1]) && word.Skip(2).All(char.IsLower);

    private static bool IsJoiner(string text, int i) =>
        (text[i] is '\'' or '’') && i > 0 && char.IsLetter(text[i - 1]);

    /// <summary>¿La palabra que empieza en <paramref name="wordStart"/> abre una oración?</summary>
    public static bool IsSentenceStart(string text, int wordStart)
    {
        var i = wordStart - 1;
        while (i >= 0 && (text[i] is ' ' or '\t' or '¿' or '¡' or '"' or '«' or '(' or '“' or '\'' or '—' or '-'))
            i--;
        if (i < 0) return true;
        if (text[i] is not ('.' or '!' or '?' or '…')) return false;
        if (text[i] != '.') return true;

        // Abreviaturas ("Sr.", "etc.", "pág.") e iniciales ("J. Pérez") no cierran la oración.
        var end = i;
        var start = end;
        while (start > 0 && (char.IsLetter(text[start - 1]) || text[start - 1] == '.')) start--;
        var previous = text[start..end];
        if (previous.Length == 1 && char.IsUpper(previous[0])) return false;
        return !Abbreviations.Contains(previous.TrimEnd('.'));
    }
}
