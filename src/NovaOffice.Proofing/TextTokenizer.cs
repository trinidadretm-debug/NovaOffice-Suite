using System.Globalization;
using System.Text;

namespace NovaOffice.Proofing;

public readonly record struct WordToken(int Start, int Length, string Text)
{
    public int End => Start + Length;
}

/// <summary>Divide un párrafo en palabras revisables y ofrece utilidades de texto.</summary>
public static class TextTokenizer
{
    /// <summary>
    /// Palabras formadas por letras (incluidas tildes y ñ), con apóstrofos o guiones internos.
    /// Se omiten las que contienen dígitos, las direcciones web/correo y las siglas en mayúsculas.
    /// </summary>
    public static IEnumerable<WordToken> Words(string text)
    {
        var i = 0;
        while (i < text.Length)
        {
            if (!char.IsLetter(text[i]))
            {
                i++;
                continue;
            }

            var start = i;
            while (i < text.Length && (char.IsLetterOrDigit(text[i]) || IsInnerJoiner(text, i)))
                i++;

            var chunkStart = FindChunkStart(text, start);
            var chunkEnd = FindChunkEnd(text, i);
            var chunk = text[chunkStart..chunkEnd];
            var word = text[start..i];

            if (word.Any(char.IsDigit) || LooksLikeUrlOrEmail(chunk) || IsAcronym(word)) continue;
            // Letras sueltas pegadas a cifras o guiones son códigos (P-001, A4), no palabras.
            if (word.Length == 1 && chunk.Any(c => char.IsDigit(c) || c == '-')) continue;
            yield return new WordToken(start, i - start, word);
        }
    }

    private static bool IsInnerJoiner(string text, int i) =>
        (text[i] is '\'' or '’' or '-') && i > 0 && i + 1 < text.Length
        && char.IsLetter(text[i - 1]) && char.IsLetter(text[i + 1]);

    private static int FindChunkStart(string text, int i)
    {
        while (i > 0 && !char.IsWhiteSpace(text[i - 1])) i--;
        return i;
    }

    private static int FindChunkEnd(string text, int i)
    {
        while (i < text.Length && !char.IsWhiteSpace(text[i])) i++;
        return i;
    }

    public static bool LooksLikeUrlOrEmail(string chunk) =>
        chunk.Contains("://", StringComparison.Ordinal) || chunk.Contains('@')
        || chunk.StartsWith("www.", StringComparison.OrdinalIgnoreCase);

    private static bool IsAcronym(string word) => word.Length > 1 && word.All(c => !char.IsLetter(c) || char.IsUpper(c));

    public static string RemoveDiacritics(string text)
    {
        var normalized = text.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(normalized.Length);
        foreach (var c in normalized)
        {
            // Se conserva la ñ: en español es otra letra, no una n con tilde.
            if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark || c == '̃')
                sb.Append(c);
        }
        return sb.ToString().Normalize(NormalizationForm.FormC);
    }

    /// <summary>Aplica a <paramref name="replacement"/> el uso de mayúsculas de <paramref name="original"/>.</summary>
    public static string MatchCase(string original, string replacement)
    {
        if (original.Length == 0 || replacement.Length == 0) return replacement;
        if (original.Length > 1 && original.All(c => !char.IsLetter(c) || char.IsUpper(c)))
            return replacement.ToUpper(CultureInfo.CurrentCulture);
        if (char.IsUpper(original[0]))
            return char.ToUpper(replacement[0], CultureInfo.CurrentCulture) + replacement[1..];
        return replacement;
    }
}
