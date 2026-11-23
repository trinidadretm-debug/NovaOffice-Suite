using System.Text.RegularExpressions;

namespace NovaOffice.Proofing;

public enum ProofingIssueKind { Spelling, Grammar, Style }

/// <summary>Error encontrado en un párrafo: posición, tipo, explicación y sugerencias.</summary>
public sealed record ProofingIssue(int Start, int Length, ProofingIssueKind Kind, string Text, string Message,
    IReadOnlyList<string> Suggestions)
{
    public int End => Start + Length;
}

/// <summary>Revisor gramatical. El local funciona sin IA; en la fase 6 se añade uno con IA.</summary>
public interface IGrammarChecker
{
    IReadOnlyList<ProofingIssue> Check(string paragraph, ProofingLanguage language);
}

/// <summary>
/// Reglas locales seguras (pocos falsos positivos) de gramática y estilo para español e inglés.
/// Se subrayan en azul.
/// </summary>
public sealed partial class LocalGrammarChecker : IGrammarChecker
{
    public int LongSentenceWords { get; set; } = 45;

    public IReadOnlyList<ProofingIssue> Check(string text, ProofingLanguage language)
    {
        var issues = new List<ProofingIssue>();
        if (string.IsNullOrWhiteSpace(text)) return issues;

        foreach (Match m in RepeatedWord().Matches(text))
        {
            if (m.Groups[1].Value.Any(char.IsDigit)) continue;
            issues.Add(new ProofingIssue(m.Index, m.Length, ProofingIssueKind.Grammar, m.Value,
                "Palabra repetida.", new[] { m.Groups[1].Value }));
        }

        foreach (Match m in SpaceBeforePunctuation().Matches(text))
            issues.Add(new ProofingIssue(m.Index, m.Length, ProofingIssueKind.Grammar, m.Value,
                "Sobra el espacio antes del signo de puntuación.", new[] { m.Value.TrimStart() }));

        foreach (Match m in MissingSpaceAfterPunctuation().Matches(text))
            issues.Add(new ProofingIssue(m.Index, m.Length, ProofingIssueKind.Grammar, m.Value,
                "Falta un espacio después del signo de puntuación.", new[] { m.Value[0] + " " + m.Value[1..] }));

        foreach (Match m in MultipleSpaces().Matches(text))
            issues.Add(new ProofingIssue(m.Index, m.Length, ProofingIssueKind.Style, m.Value,
                "Hay varios espacios seguidos.", new[] { " " }));

        if (language.IsSpanish) CheckSpanish(text, issues);
        else CheckEnglish(text, issues);

        CheckLongSentences(text, issues);
        return issues.OrderBy(i => i.Start).ToList();
    }

    private static void CheckSpanish(string text, List<ProofingIssue> issues)
    {
        foreach (Match m in AEl().Matches(text))
        {
            var contraction = m.Groups[1].Value.Equals("a", StringComparison.OrdinalIgnoreCase) ? "al" : "del";
            issues.Add(new ProofingIssue(m.Index, m.Length, ProofingIssueKind.Grammar, m.Value,
                $"Se escribe la contracción «{contraction}».", new[] { TextTokenizer.MatchCase(m.Value, contraction) }));
        }

        foreach (Match m in HaberSi().Matches(text))
            issues.Add(new ProofingIssue(m.Index, m.Length, ProofingIssueKind.Grammar, m.Value,
                "Probablemente quiso decir «a ver si».", new[] { TextTokenizer.MatchCase(m.Value, "a ver si") }));

        // Signos de apertura y cierre en la misma oración.
        foreach (var (open, close) in new[] { ('¿', '?'), ('¡', '!') })
        {
            foreach (var (start, length) in Sentences(text))
            {
                var sentence = text.Substring(start, length);
                var opens = sentence.Count(c => c == open);
                var closes = sentence.Count(c => c == close);
                if (closes > 0 && opens == 0)
                    issues.Add(new ProofingIssue(start, length, ProofingIssueKind.Grammar, sentence.Trim(),
                        $"En español la pregunta o exclamación se abre con «{open}».", Array.Empty<string>()));
                else if (opens > 0 && closes == 0)
                    issues.Add(new ProofingIssue(start, length, ProofingIssueKind.Grammar, sentence.Trim(),
                        $"Falta el signo de cierre «{close}».", Array.Empty<string>()));
            }
        }
    }

    private static void CheckEnglish(string text, List<ProofingIssue> issues)
    {
        foreach (Match m in EnglishA().Matches(text))
        {
            var next = m.Groups[2].Value.ToLowerInvariant();
            if (next.StartsWith("uni") || next.StartsWith("eu") || next.StartsWith("one") || next.StartsWith("use")
                || next.StartsWith("usu") || next.StartsWith("ur")) continue;
            var fixedText = TextTokenizer.MatchCase(m.Groups[1].Value, "an") + " " + m.Groups[2].Value;
            issues.Add(new ProofingIssue(m.Index, m.Length, ProofingIssueKind.Grammar, m.Value,
                "Use “an” before a vowel sound.", new[] { fixedText }));
        }

        foreach (Match m in LowercaseI().Matches(text))
            issues.Add(new ProofingIssue(m.Index + m.Value.IndexOf('i'), 1, ProofingIssueKind.Grammar, "i",
                "The pronoun “I” is always capitalized.", new[] { "I" }));
    }

    private void CheckLongSentences(string text, List<ProofingIssue> issues)
    {
        foreach (var (start, length) in Sentences(text))
        {
            var words = TextTokenizer.Words(text.Substring(start, length)).Count();
            if (words > LongSentenceWords)
                issues.Add(new ProofingIssue(start, length, ProofingIssueKind.Style, text.Substring(start, length),
                    $"Oración muy larga ({words} palabras). Considere dividirla.", Array.Empty<string>()));
        }
    }

    private static IEnumerable<(int Start, int Length)> Sentences(string text)
    {
        var start = 0;
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] is '.' or '?' or '!' or '…' && (i + 1 == text.Length || char.IsWhiteSpace(text[i + 1])))
            {
                if (i + 1 - start > 1) yield return (start, i + 1 - start);
                start = i + 1;
                while (start < text.Length && char.IsWhiteSpace(text[start])) start++;
                i = start - 1;
            }
        }
        if (start < text.Length && text[start..].Trim().Length > 0) yield return (start, text.Length - start);
    }

    [GeneratedRegex(@"\b(\p{L}+)\s+\1\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex RepeatedWord();

    [GeneratedRegex(@"(?<=\p{L}) +[,.;:!?](?!\d)")]
    private static partial Regex SpaceBeforePunctuation();

    [GeneratedRegex(@"[,;]\p{L}")]
    private static partial Regex MissingSpaceAfterPunctuation();

    [GeneratedRegex(@"(?<=\S) {2,}(?=\S)")]
    private static partial Regex MultipleSpaces();

    [GeneratedRegex(@"\b(a|de) el\b(?!\s*[,.;:]?\s*$)", RegexOptions.IgnoreCase)]
    private static partial Regex AEl();

    [GeneratedRegex(@"\bhaber si\b", RegexOptions.IgnoreCase)]
    private static partial Regex HaberSi();

    [GeneratedRegex(@"\b(a) ([aeiouAEIOU]\p{L}*)")]
    private static partial Regex EnglishA();

    [GeneratedRegex(@"(?:^|\s)i(?=[\s,.;:!?']|$)")]
    private static partial Regex LowercaseI();
}
